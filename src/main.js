import { loadOfficeState, saveOfficeState, defaultOfficeState } from "./storage.js";
import { MISSIONS } from "./missions.js";
import { evaluateCell, computePivotTable } from "./formula-engine.js";
import { exportDocx, importDocx } from "./ooxml/docx.js";
import { exportXlsx, importXlsxWorkbook } from "./ooxml/xlsx.js";
import { exportPptx, importPptx } from "./ooxml/pptx.js";
import { runSql, exportSqlScript, importSqlScript, createStarterDatabase } from "./sql-engine.js";
import { initPwa } from "./pwa.js";

initPwa();

const appEl = document.getElementById("app");
const modalRoot = document.getElementById("modalRoot");
let state = loadOfficeState();
let activeCell = "B6";
let activeSlideIdx = 0;
let selectedSlideItemId = null;
let showPivot = false;
let pivotGroupCol = "A", pivotValCol = "B", pivotAgg = "SUM";
let baseSubView = "tables"; // tables | sql | form | report
let activeTableName = "heroes";
let reportSource = "join"; // join | table:<name>
let lastSqlResult = null;
let pyodideInstance = null;
let pyodideStatus = "offline";
let qbTable = "heroes", qbFilterCol = "level", qbFilterOp = ">=", qbFilterVal = "6", qbOrderCol = "level";

const COLS = ["A", "B", "C", "D", "E", "F", "G", "H"];
const ROWS = 14;

const SLIDE_THEMES = {
  cream: { name: "Classic Cream", bg: "linear-gradient(135deg,#fffdf7,#fef3c7)", ink: "#1b2a4a" },
  midnight: { name: "Midnight Arcade", bg: "linear-gradient(135deg,#1e293b,#0f172a)", ink: "#f8fafc" },
  emerald: { name: "Emerald Lab", bg: "linear-gradient(135deg,#ecfdf5,#d1fae5)", ink: "#064e3b" },
  plum: { name: "Royal Plum", bg: "linear-gradient(135deg,#faf5ff,#f3e8ff)", ink: "#3b0764" }
};

const WRITER_FONTS = {
  sans: "system-ui, -apple-system, sans-serif",
  serif: "Georgia, 'Times New Roman', serif",
  mono: "ui-monospace, Consolas, monospace"
};
const WRITER_MARGINS = { narrow: "14px 16px", normal: "24px 28px", wide: "36px 52px" };

function esc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function ico(name) {
  return `<img class="px-ico" src="./assets/icons/${name}.png" alt="" />`;
}

function getCurSheet() {
  if (!Array.isArray(state.sheets) || state.sheets.length === 0) state.sheets = defaultOfficeState().sheets;
  if (state.activeSheetIdx >= state.sheets.length) state.activeSheetIdx = 0;
  return state.sheets[state.activeSheetIdx];
}

function showToast(msg) {
  const el = document.createElement("div");
  el.className = "resume-toast is-visible";
  el.textContent = msg;
  document.body.appendChild(el);
  setTimeout(() => { el.classList.remove("is-visible"); setTimeout(() => el.remove(), 300); }, 2500);
}

function downloadBlob(bytes, filename, mime) {
  const blob = new Blob([bytes], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function persist(reRender = false) {
  const res = saveOfficeState(state);
  if (res.newlyCompleted.length > 0) {
    res.newlyCompleted.forEach((m) => showToast(`★ Mission Complete: ${m.title} (+${m.stars} ★)!`));
    render();
  } else if (reRender) {
    render();
  }
}

function renderMissionsPanel() {
  if (!state.showMissions) return "";
  const doneSet = new Set(state.completedMissionIds || []);
  const appMissions = MISSIONS.filter((m) => m.app === state.activeApp);
  const appDone = appMissions.filter((m) => doneSet.has(m.id)).length;
  return `
    <aside class="pixel-panel missions-aside" style="padding:12px;">
      <div class="section-head" style="margin-bottom:8px;">
        <h2 style="font-size:14px;margin:0;">🎓 Guided Missions (${appDone}/${appMissions.length})</h2>
      </div>
      ${appMissions
        .map((m) => {
          const done = doneSet.has(m.id);
          return `
            <div class="mission-card${done ? " is-done" : ""}">
              <div style="font-family:var(--font-mono);font-weight:900;display:flex;justify-content:space-between;">
                <span>${done ? "✅" : "⬜"} ${esc(m.title)}</span>
                <span style="color:#b7791f;">★${m.stars}</span>
              </div>
              <div style="color:var(--ink-muted);margin-top:3px;line-height:1.35;">${esc(m.desc)}</div>
            </div>
          `;
        })
        .join("")}
    </aside>
  `;
}

function renderWriterWorkspace() {
  const plain = String(state.writerHtml || "").replace(/<[^>]+>/g, " ").trim();
  const words = plain ? plain.split(/\s+/).length : 0;
  const fontCss = WRITER_FONTS[state.writerFont] || WRITER_FONTS.sans;
  const padCss = WRITER_MARGINS[state.writerMargin] || WRITER_MARGINS.normal;
  return `
    <div>
      <div id="writerEditor" class="writer-page" contenteditable="true" spellcheck="true" style="font-family:${fontCss};font-size:${state.writerSize || "16px"};padding:${padCss};">${state.writerHtml}</div>
      <div class="no-print" style="display:flex;justify-content:space-between;font-family:var(--font-mono);font-size:12px;color:var(--ink-muted);margin-top:6px;padding:0 4px;">
        <span id="writerStats">Words: ${words} · Characters: ${plain.length}</span>
        <span>Auto-saved ✓</span>
      </div>
    </div>
  `;
}

function renderSheetsChart(sheet) {
  const rows = [];
  for (let r = 2; r <= 12; r++) {
    const label = String(evaluateCell(`A${r}`, sheet.cells, new Set(), state.sheets) || "").trim();
    const val = Number(evaluateCell(`B${r}`, sheet.cells, new Set(), state.sheets));
    if (label && label.toLowerCase() !== "total" && Number.isFinite(val) && val > 0) {
      rows.push({ label: label.slice(0, 10), val });
    }
  }
  if (rows.length < 2) return "";
  const colors = ["#2563eb", "#10b981", "#f59e0b", "#ec4899", "#8b5cf6", "#0ea5e9"];
  const maxV = Math.max(...rows.map((x) => x.val), 1);
  const w = Math.max(260, rows.length * 76);

  let svgInner = "";
  if (state.chartType === "line") {
    const pts = rows.map((it, i) => `${38 + i * 72},${90 - Math.round((it.val / maxV) * 68)}`).join(" ");
    svgInner = `<polyline points="${pts}" fill="none" stroke="#2563eb" stroke-width="3"/>` +
      rows.map((it, i) => {
        const x = 38 + i * 72, y = 90 - Math.round((it.val / maxV) * 68);
        return `<circle cx="${x}" cy="${y}" r="5" fill="#ef4444"/><text x="${x}" y="${y - 7}" text-anchor="middle" font-size="11" font-weight="bold" font-family="monospace">${it.val}</text><text x="${x}" y="106" text-anchor="middle" font-size="10" font-family="monospace">${esc(it.label)}</text>`;
      }).join("");
  } else if (state.chartType === "pie") {
    const total = rows.reduce((s, r) => s + r.val, 0);
    let ang = -Math.PI / 2;
    const slices = rows.map((it, i) => {
      const sliceAng = (it.val / total) * Math.PI * 2;
      const x1 = 62 + 44 * Math.cos(ang), y1 = 58 + 44 * Math.sin(ang);
      ang += sliceAng;
      const x2 = 62 + 44 * Math.cos(ang), y2 = 58 + 44 * Math.sin(ang);
      const large = sliceAng > Math.PI ? 1 : 0;
      const leg = `<rect x="130" y="${16 + i * 18}" width="12" height="12" fill="${colors[i % colors.length]}"/><text x="148" y="${26 + i * 18}" font-size="11" font-family="monospace">${esc(it.label)}: ${it.val} (${Math.round((it.val / total) * 100)}%)</text>`;
      return `<path d="M62,58 L${x1.toFixed(1)},${y1.toFixed(1)} A44,44 0 ${large},1 ${x2.toFixed(1)},${y2.toFixed(1)} Z" fill="${colors[i % colors.length]}" stroke="#1b2a4a" stroke-width="1.5"/>${leg}`;
    }).join("");
    svgInner = slices;
  } else {
    svgInner = rows.map((it, i) => {
      const h = Math.round((it.val / maxV) * 68);
      const x = 18 + i * 72, y = 90 - h;
      return `<rect x="${x}" y="${y}" width="44" height="${h}" fill="${colors[i % colors.length]}" stroke="#1b2a4a" stroke-width="2"/><text x="${x + 22}" y="${y - 4}" text-anchor="middle" font-size="11" font-weight="bold" font-family="monospace">${it.val}</text><text x="${x + 22}" y="106" text-anchor="middle" font-size="10" font-family="monospace">${esc(it.label)}</text>`;
    }).join("");
  }

  return `
    <div class="pixel-panel-soft" style="padding:10px;margin-top:10px;">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;flex-wrap:wrap;gap:6px;">
        <span style="font-family:var(--font-mono);font-size:12px;font-weight:900;">📊 Live Chart (${esc(sheet.name)})</span>
        <div class="hud-group no-print">
          <button type="button" class="btn btn-sm${state.chartType === "bar" ? " btn-primary" : ""}" data-chart-type="bar">Bar</button>
          <button type="button" class="btn btn-sm${state.chartType === "line" ? " btn-primary" : ""}" data-chart-type="line">Line</button>
          <button type="button" class="btn btn-sm${state.chartType === "pie" ? " btn-primary" : ""}" data-chart-type="pie">Pie</button>
        </div>
      </div>
      <svg viewBox="0 0 ${w} 118" style="width:100%;max-height:145px;background:#fff;border:2px solid #1b2a4a;border-radius:8px;display:block;">${svgInner}</svg>
    </div>
  `;
}

function renderPivotPanel(sheet) {
  if (!showPivot) return "";
  const pivotRows = computePivotTable(sheet.cells, pivotGroupCol, pivotValCol, pivotAgg, ROWS, state.sheets);
  return `
    <div class="pixel-panel" style="padding:10px;margin-top:10px;">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
        <strong style="font-family:var(--font-mono);font-size:13px;">🔄 Interactive Pivot Table (${esc(sheet.name)})</strong>
        <div class="hud-group no-print">
          <label style="font-size:11.5px;font-family:var(--font-mono);">Group:
            <select id="selPivotGroup" class="pixel-input" style="padding:2px 6px;font-size:11.5px;">${COLS.map((c) => `<option value="${c}"${c === pivotGroupCol ? " selected" : ""}>Col ${c}</option>`).join("")}</select>
          </label>
          <label style="font-size:11.5px;font-family:var(--font-mono);">Values:
            <select id="selPivotVal" class="pixel-input" style="padding:2px 6px;font-size:11.5px;">${COLS.map((c) => `<option value="${c}"${c === pivotValCol ? " selected" : ""}>Col ${c}</option>`).join("")}</select>
          </label>
          <select id="selPivotAgg" class="pixel-input" style="padding:2px 6px;font-size:11.5px;">
            ${["SUM", "AVG", "COUNT"].map((a) => `<option value="${a}"${a === pivotAgg ? " selected" : ""}>${a}</option>`).join("")}
          </select>
        </div>
      </div>
      <div class="sheet-wrap">
        <table class="sheet-table">
          <thead><tr><th>Group (Col ${pivotGroupCol})</th><th>Row Count</th><th>${pivotAgg} of Col ${pivotValCol}</th></tr></thead>
          <tbody>
            ${pivotRows.length === 0 ? `<tr><td colspan="3" style="padding:8px;text-align:center;">No grouped rows yet!</td></tr>` : pivotRows.map((r) => `<tr><td style="padding:5px 8px;font-weight:900;">${esc(r.label)}</td><td style="padding:5px 8px;">${r.count}</td><td style="padding:5px 8px;font-weight:900;color:#15803d;">${r.value}</td></tr>`).join("")}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function renderSheetsWorkspace() {
  const sheet = getCurSheet();
  const rawVal = sheet.cells[activeCell] ?? "";
  return `
    <div>
      <div class="pixel-panel-soft no-print" style="display:flex;gap:6px;align-items:center;padding:6px 10px;margin-bottom:8px;flex-wrap:wrap;">
        <span style="font-family:var(--font-mono);font-weight:900;background:#1b2a4a;color:#fff;padding:3px 8px;border-radius:6px;font-size:12px;">${activeCell}</span>
        <span style="font-family:var(--font-mono);font-weight:900;color:var(--ink-muted);">fx</span>
        <input id="formulaBar" class="pixel-input" type="text" value="${esc(rawVal)}" placeholder="=SUM(B2:B5), =SUMIF(...), =Sales!B6..." style="flex:1;min-width:160px;padding:4px 8px;font-size:13px;" />
        <button type="button" class="btn btn-sm" data-fn="=SUM(B2:B5)">+SUM</button>
        <button type="button" class="btn btn-sm" data-fn="=AVERAGE(B2:B5)">+AVG</button>
        <button type="button" class="btn btn-sm" data-fn='=SUMIF(A2:A5,"Drinks",B2:B5)'>+SUMIF</button>
        <button type="button" class="btn btn-sm" data-fn='=IF(B6>40,"Great!","Keep Going")'>+IF</button>
      </div>

      <div class="sheet-wrap">
        <table class="sheet-table">
          <thead><tr><th style="width:36px;">#</th>${COLS.map((c) => `<th>${c}</th>`).join("")}</tr></thead>
          <tbody>
            ${Array.from({ length: ROWS }, (_, rIdx) => {
              const r = rIdx + 1;
              return `<tr><th>${r}</th>${COLS.map((c) => {
                const ref = `${c}${r}`;
                const isAct = ref === activeCell;
                const fmt = sheet.formats?.[ref] || {};
                let disp = evaluateCell(ref, sheet.cells, new Set(), state.sheets, sheet.name);
                if (fmt.currency && disp !== "" && Number.isFinite(Number(disp))) disp = `$${Number(disp).toFixed(2)}`;
                else if (fmt.percent && disp !== "" && Number.isFinite(Number(disp))) disp = `${Number(disp)}%`;
                const style = `${fmt.bold ? "font-weight:900;" : ""}${fmt.bg ? `background:${fmt.bg};` : ""}`;
                return `<td class="${isAct ? "is-active" : ""}" style="${style}" data-cell="${ref}">
                  <input class="sheet-cell-input" data-cell-input="${ref}" value="${esc(isAct ? (sheet.cells[ref] ?? "") : disp)}" style="${fmt.bold ? "font-weight:900;" : ""}" />
                </td>`;
              }).join("")}</tr>`;
            }).join("")}
          </tbody>
        </table>
      </div>

      <div class="hud-group no-print" style="margin-top:8px;flex-wrap:wrap;">
        ${state.sheets.map((sh, idx) => `<button type="button" class="btn btn-sm${idx === state.activeSheetIdx ? " btn-primary" : ""}" data-sheet-tab="${idx}">📄 ${esc(sh.name)}</button>`).join("")}
        <button type="button" class="btn btn-gold btn-sm" id="btnAddSheet">+ Add Sheet</button>
        ${state.sheets.length > 1 ? `<button type="button" class="btn btn-sm" id="btnDelSheet">🗑 Delete Sheet</button>` : ""}
      </div>

      ${renderPivotPanel(sheet)}
      ${renderSheetsChart(sheet)}
    </div>
  `;
}

function renderSlidesWorkspace() {
  if (activeSlideIdx >= state.slides.length) activeSlideIdx = Math.max(0, state.slides.length - 1);
  const slide = state.slides[activeSlideIdx];
  const theme = SLIDE_THEMES[state.slidesTheme] || SLIDE_THEMES.cream;
  const selItem = (slide.items || []).find((x) => x.id === selectedSlideItemId);
  return `
    <div>
      <div class="slides-editor-grid">
        <div class="slide-filmstrip no-print">
          ${state.slides.map((sl, idx) => `<button type="button" class="slide-thumb${idx === activeSlideIdx ? " is-active" : ""}" data-slide-idx="${idx}"><strong>#${idx + 1}</strong> ${esc((sl.items?.[0]?.text || `Slide ${idx + 1}`).slice(0, 22))}</button>`).join("")}
        </div>
        <div id="slideStage" class="slide-stage" style="background:${theme.bg};color:${theme.ink};">
          ${(slide.items || []).map((it) => {
            const sel = it.id === selectedSlideItemId;
            const fontSz = it.kind === "title" ? "clamp(18px,3vw,26px)" : it.kind === "star" ? "clamp(20px,3.2vw,28px)" : "clamp(13px,2vw,16px)";
            return `<div class="slide-item${sel ? " is-selected" : ""}" data-item-id="${it.id}" style="left:${it.x}%;top:${it.y}%;width:${it.w}%;height:${it.h}%;background:${it.bg || "transparent"};color:${it.color || theme.ink};font-size:${fontSz};">
              ${it.img ? `<img src="${it.img}" alt="" style="max-height:100%;image-rendering:pixelated;pointer-events:none;" />` : `<textarea class="slide-item-edit" data-item-text="${it.id}">${esc(it.text)}</textarea>`}
            </div>`;
          }).join("")}
        </div>
      </div>
    </div>
  `;
}

function renderBaseWorkspace() {
  if (!state.db || !state.db.tables) state.db = createStarterDatabase();
  const tableNames = Object.keys(state.db.tables);
  if (!state.db.tables[activeTableName]) activeTableName = tableNames[0] || "heroes";
  const tbl = state.db.tables[activeTableName];
  if (!state.db.tables[qbTable]) qbTable = tableNames[0];
  const qbCols = state.db.tables[qbTable].columns.map((c) => c.name);
  if (!qbCols.includes(qbFilterCol)) qbFilterCol = qbCols[0];
  if (!qbCols.includes(qbOrderCol)) qbOrderCol = qbCols[0];

  let bodyHtml = "";
  if (baseSubView === "tables") {
    bodyHtml = `
      <div class="pixel-panel" style="padding:12px;">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
          <div class="hud-group">
            ${tableNames.map((t) => `<button type="button" class="btn btn-sm${t === activeTableName ? " btn-primary" : ""}" data-db-table="${esc(t)}">📋 ${esc(t)} (${state.db.tables[t].rows.length})</button>`).join("")}
          </div>
          <button type="button" class="btn btn-gold btn-sm" id="btnNewTable">+ New Table</button>
        </div>
        <div class="sheet-wrap">
          <table class="sheet-table">
            <thead><tr>${tbl.columns.map((c) => `<th>${esc(c.name)} <span style="font-size:10px;opacity:0.7;">(${c.type})</span></th>`).join("")}<th class="no-print" style="width:48px;">Del</th></tr></thead>
            <tbody>${tbl.rows.map((r, idx) => `<tr>${tbl.columns.map((c) => `<td style="padding:5px 8px;">${esc(r[c.name] ?? "")}</td>`).join("")}<td class="no-print" style="text-align:center;"><button type="button" class="btn btn-danger btn-sm" data-del-row="${idx}" style="padding:2px 6px;">✕</button></td></tr>`).join("")}</tbody>
          </table>
        </div>
      </div>
    `;
  } else if (baseSubView === "sql") {
    bodyHtml = `
      <div class="pixel-panel" style="padding:12px;">
        <div class="pixel-panel-soft no-print" style="padding:8px 10px;margin-bottom:10px;">
          <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin-bottom:6px;">🧩 Visual No-Code Query Builder (Auto-Writes SQL!)</div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">
            <select id="qbTable" class="pixel-input" style="padding:3px 6px;font-size:12px;">${tableNames.map((t) => `<option value="${esc(t)}"${t === qbTable ? " selected" : ""}>FROM ${esc(t)}</option>`).join("")}</select>
            <select id="qbCol" class="pixel-input" style="padding:3px 6px;font-size:12px;">${qbCols.map((c) => `<option value="${esc(c)}"${c === qbFilterCol ? " selected" : ""}>WHERE ${esc(c)}</option>`).join("")}</select>
            <select id="qbOp" class="pixel-input" style="padding:3px 6px;font-size:12px;">${[">=", "<=", "=", ">", "<", "LIKE"].map((o) => `<option value="${o}"${o === qbFilterOp ? " selected" : ""}>${o}</option>`).join("")}</select>
            <input id="qbVal" class="pixel-input" type="text" value="${esc(qbFilterVal)}" placeholder="Value..." style="width:90px;padding:3px 6px;font-size:12px;" />
            <select id="qbOrder" class="pixel-input" style="padding:3px 6px;font-size:12px;">${qbCols.map((c) => `<option value="${esc(c)}"${c === qbOrderCol ? " selected" : ""}>ORDER BY ${esc(c)}</option>`).join("")}</select>
            <button type="button" class="btn btn-gold btn-sm" id="btnBuildSql">✨ Build & Run</button>
          </div>
        </div>
        <div class="hud-group no-print" style="margin-bottom:8px;flex-wrap:wrap;">
          <span style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Presets:</span>
          <button type="button" class="btn btn-sm" data-sql-preset="SELECT name, specialty, level FROM heroes WHERE level >= 6 ORDER BY level DESC;">Filter (WHERE)</button>
          <button type="button" class="btn btn-sm" data-sql-preset="SELECT heroes.name, quests.world, quests.stars FROM heroes INNER JOIN quests ON heroes.id = quests.hero_id ORDER BY quests.stars DESC;">Join Tables</button>
          <button type="button" class="btn btn-sm" data-sql-preset="SELECT hero_id, COUNT(*) AS runs, SUM(stars) AS total_stars FROM quests GROUP BY hero_id ORDER BY total_stars DESC;">Summary (GROUP BY)</button>
        </div>
        <textarea id="sqlInput" class="pixel-input" rows="3" style="width:100%;font-family:var(--font-mono);font-size:13px;box-sizing:border-box;margin-bottom:8px;">${esc(state.dbSql || "")}</textarea>
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
          <button type="button" class="btn btn-primary btn-sm" id="btnRunSql">▶ Run SQL Query</button>
          <span style="font-family:var(--font-mono);font-size:12px;color:var(--ink-muted);">${esc(lastSqlResult?.message || "Ready to query!")}</span>
        </div>
        ${lastSqlResult && lastSqlResult.columns.length > 0 ? `<div class="sheet-wrap"><table class="sheet-table"><thead><tr>${lastSqlResult.columns.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${lastSqlResult.rows.map((r) => `<tr>${lastSqlResult.columns.map((c) => `<td style="padding:5px 8px;">${esc(r[c] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody></table></div>` : ""}
      </div>
    `;
  } else if (baseSubView === "form") {
    bodyHtml = `
      <div class="pixel-panel" style="padding:14px;max-width:480px;">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
          <h3 style="font-family:var(--font-mono);margin:0;">📝 Data Entry Form: ${esc(activeTableName)}</h3>
          <select id="selFormTable" class="pixel-input" style="padding:4px 8px;font-size:12px;">${tableNames.map((t) => `<option value="${esc(t)}"${t === activeTableName ? " selected" : ""}>${esc(t)}</option>`).join("")}</select>
        </div>
        <form id="dbEntryForm" style="display:flex;flex-direction:column;gap:8px;">
          ${tbl.columns.map((c) => `<label style="font-family:var(--font-mono);font-size:12px;font-weight:900;display:flex;flex-direction:column;gap:3px;">${esc(c.name)} (${c.type}):<input class="pixel-input" name="${esc(c.name)}" type="${c.type === "INTEGER" || c.type === "REAL" ? "number" : "text"}" required style="padding:6px 8px;" /></label>`).join("")}
          <button type="submit" class="btn btn-primary" style="margin-top:6px;justify-content:center;">➕ Save Record to "${esc(activeTableName)}"</button>
        </form>
      </div>
    `;
  } else {
    let summary;
    if (reportSource === "join" && state.db.tables.heroes && state.db.tables.quests) {
      summary = runSql(state.db, "SELECT heroes.name, quests.world, quests.stars FROM heroes INNER JOIN quests ON heroes.id = quests.hero_id ORDER BY quests.stars DESC;");
    } else {
      const tName = reportSource.startsWith("table:") ? reportSource.slice(6) : tableNames[0];
      summary = runSql(state.db, `SELECT * FROM ${state.db.tables[tName] ? tName : tableNames[0]};`);
    }
    bodyHtml = `
      <div class="writer-page">
        <div class="no-print" style="margin-bottom:10px;display:flex;gap:8px;align-items:center;">
          <strong style="font-family:var(--font-mono);font-size:12px;">Report Source:</strong>
          <select id="selReportSrc" class="pixel-input" style="padding:4px 8px;font-size:12px;">
            <option value="join"${reportSource === "join" ? " selected" : ""}>Joined Heroes + Quests Summary</option>
            ${tableNames.map((t) => `<option value="table:${esc(t)}"${reportSource === `table:${t}` ? " selected" : ""}>Table: ${esc(t)}</option>`).join("")}
          </select>
        </div>
        <h1>🗄️ Database Report: ${esc(state.dbTitle)}</h1>
        <p><strong>Total Records Shown:</strong> ${summary.rows.length} · <strong>Tables in Database:</strong> ${tableNames.join(", ")}</p>
        <table><thead><tr>${summary.columns.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${summary.rows.map((r) => `<tr>${summary.columns.map((c) => `<td>${esc(r[c] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody></table>
      </div>
    `;
  }

  return `<div>${bodyHtml}</div>`;
}

function openPresentOverlay() {
  state.flags.launchedPresent = true;
  persist(false);
  let pIdx = activeSlideIdx;
  const theme = SLIDE_THEMES[state.slidesTheme] || SLIDE_THEMES.cream;
  function drawPresent() {
    const sl = state.slides[pIdx];
    modalRoot.innerHTML = `
      <div class="present-overlay">
        <div class="slide-stage" style="max-width:960px;background:${theme.bg};color:${theme.ink};">
          ${(sl.items || []).map((it) => `<div class="slide-item" style="left:${it.x}%;top:${it.y}%;width:${it.w}%;height:${it.h}%;background:${it.bg || "transparent"};color:${it.color || theme.ink};font-size:${it.kind === "title" ? "30px" : "20px"};cursor:default;">${it.img ? `<img src="${it.img}" alt="" style="max-height:100%;image-rendering:pixelated;" />` : esc(it.text)}</div>`).join("")}
        </div>
        <div class="hud-group" style="margin-top:14px;">
          <button type="button" class="btn btn-sm" id="btnPresPrev" ${pIdx === 0 ? "disabled" : ""}>◀ Prev</button>
          <span class="hud-pill" style="background:#fff;">Slide ${pIdx + 1} / ${state.slides.length}</span>
          <button type="button" class="btn btn-sm" id="btnPresNext" ${pIdx >= state.slides.length - 1 ? "disabled" : ""}>Next ▶</button>
          <button type="button" class="btn btn-danger btn-sm" id="btnPresExit">✕ Exit (Esc)</button>
        </div>
      </div>
    `;
    modalRoot.querySelector("#btnPresPrev")?.addEventListener("click", () => { if (pIdx > 0) { pIdx--; drawPresent(); } });
    modalRoot.querySelector("#btnPresNext")?.addEventListener("click", () => { if (pIdx < state.slides.length - 1) { pIdx++; drawPresent(); } });
    modalRoot.querySelector("#btnPresExit")?.addEventListener("click", closePresent);
  }
  const onKey = (e) => {
    if (e.key === "Escape") closePresent();
    else if (e.key === "ArrowRight" && pIdx < state.slides.length - 1) { pIdx++; drawPresent(); }
    else if (e.key === "ArrowLeft" && pIdx > 0) { pIdx--; drawPresent(); }
  };
  function closePresent() { window.removeEventListener("keydown", onKey); modalRoot.innerHTML = ""; render(); }
  window.addEventListener("keydown", onKey);
  drawPresent();
}

function renderDockedRibbon() {
  if (state.activeApp === "writer") {
    return `
      <input id="writerFileName" class="rbn-input" type="text" value="${esc(state.writerTitle)}" style="width:118px;" title="Document Name" />
      <select id="selWriterFont" class="rbn-input" title="Font Family">
        <option value="sans"${state.writerFont === "sans" ? " selected" : ""}>Sans</option>
        <option value="serif"${state.writerFont === "serif" ? " selected" : ""}>Serif</option>
        <option value="mono"${state.writerFont === "mono" ? " selected" : ""}>Mono</option>
      </select>
      <select id="selWriterSize" class="rbn-input" title="Font Size">
        ${["14px", "16px", "18px", "22px"].map((sz) => `<option value="${sz}"${state.writerSize === sz ? " selected" : ""}>${sz}</option>`).join("")}
      </select>
      <select id="selWriterMargin" class="rbn-input" title="Page Margins">
        <option value="narrow"${state.writerMargin === "narrow" ? " selected" : ""}>Narrow</option>
        <option value="normal"${state.writerMargin === "normal" ? " selected" : ""}>Normal</option>
        <option value="wide"${state.writerMargin === "wide" ? " selected" : ""}>Wide</option>
      </select>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" data-cmd="undo" title="Undo">↩</button>
      <button type="button" class="rbn-btn" data-cmd="redo" title="Redo">↪</button>
      <button type="button" class="rbn-btn" data-cmd="formatBlock" data-val="H1" title="Heading 1">H1</button>
      <button type="button" class="rbn-btn" data-cmd="formatBlock" data-val="H2" title="Heading 2">H2</button>
      <button type="button" class="rbn-btn" data-cmd="formatBlock" data-val="P" title="Paragraph">P</button>
      <button type="button" class="rbn-btn" data-cmd="bold" title="Bold"><strong>B</strong></button>
      <button type="button" class="rbn-btn" data-cmd="italic" title="Italic"><em>I</em></button>
      <button type="button" class="rbn-btn" data-cmd="underline" title="Underline"><u>U</u></button>
      <input type="color" id="writerColor" value="#1b2a4a" title="Text Color" style="width:24px;height:24px;border:2px solid #1b2a4a;border-radius:6px;cursor:pointer;flex-shrink:0;" />
      <input type="color" id="writerHiColor" value="#fef08a" title="Highlight Color" style="width:24px;height:24px;border:2px solid #1b2a4a;border-radius:6px;cursor:pointer;flex-shrink:0;" />
      <button type="button" class="rbn-btn" data-cmd="justifyLeft" title="Align Left">⬅</button>
      <button type="button" class="rbn-btn" data-cmd="justifyCenter" title="Center">↔</button>
      <button type="button" class="rbn-btn" data-cmd="justifyRight" title="Align Right">➡</button>
      <button type="button" class="rbn-btn" data-cmd="insertUnorderedList" title="Bullet List">•</button>
      <button type="button" class="rbn-btn" data-cmd="insertOrderedList" title="Numbered List">1.</button>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" id="btnInsertTable" title="Insert Table">${ico("table")}<span class="rbn-lbl">Table</span></button>
      <button type="button" class="rbn-btn" id="btnInsertCallout" title="Insert Callout">${ico("callout")}<span class="rbn-lbl">Callout</span></button>
      <button type="button" class="rbn-btn" id="btnInsertSticker" title="Insert Sticker">⭐<span class="rbn-lbl">Sticker</span></button>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn is-primary" id="btnExportDocx" title="Save .docx">${ico("save")}<span class="rbn-lbl">Save</span></button>
      <label class="rbn-btn" title="Open .docx">${ico("open")}<span class="rbn-lbl">Open</span><input type="file" id="inpOpenDocx" accept=".docx" hidden /></label>
      <button type="button" class="rbn-btn is-gold" id="btnPrintDoc" title="Print Document">${ico("print")}<span class="rbn-lbl">Print</span></button>
    `;
  }
  if (state.activeApp === "sheets") {
    return `
      <input id="sheetFileName" class="rbn-input" type="text" value="${esc(state.sheetTitle)}" style="width:124px;" title="Workbook Name" />
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" id="btnCellBold" title="Bold"><strong>B</strong></button>
      <button type="button" class="rbn-btn" id="btnCellCurrency" title="Currency ($)">$</button>
      <button type="button" class="rbn-btn" id="btnCellPercent" title="Percent (%)">%</button>
      <button type="button" class="rbn-btn" id="btnCellFill" title="Fill Color">🎨</button>
      <button type="button" class="rbn-btn" id="btnSortAZ" title="Sort A→Z">↕<span class="rbn-lbl">Sort</span></button>
      <button type="button" class="rbn-btn${showPivot ? " is-primary" : ""}" id="btnTogglePivot" title="Toggle Pivot Table">${ico("pivot")}<span class="rbn-lbl">Pivot</span></button>
      <button type="button" class="rbn-btn" id="btnFxList" title="Formula Reference">ƒx<span class="rbn-lbl">Formulas</span></button>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn is-primary" id="btnExportXlsx" title="Save .xlsx">${ico("save")}<span class="rbn-lbl">Save</span></button>
      <label class="rbn-btn" title="Open .xlsx">${ico("open")}<span class="rbn-lbl">Open</span><input type="file" id="inpOpenXlsx" accept=".xlsx" hidden /></label>
      <button type="button" class="rbn-btn is-gold" id="btnPrintSheet" title="Print Sheet">${ico("print")}<span class="rbn-lbl">Print</span></button>
    `;
  }
  if (state.activeApp === "slides") {
    const slide = state.slides[Math.min(activeSlideIdx, state.slides.length - 1)];
    const selItem = (slide?.items || []).find((x) => x.id === selectedSlideItemId);
    return `
      <input id="slidesFileName" class="rbn-input" type="text" value="${esc(state.slidesTitle)}" style="width:118px;" title="Deck Name" />
      <button type="button" class="rbn-btn" id="btnAddSlide" title="New Slide">+Slide</button>
      <button type="button" class="rbn-btn" id="btnDupSlide" title="Duplicate Slide">❐</button>
      <button type="button" class="rbn-btn" id="btnMoveSlideUp" title="Move Slide Up" ${activeSlideIdx === 0 ? "disabled" : ""}>▲</button>
      <button type="button" class="rbn-btn" id="btnMoveSlideDown" title="Move Slide Down" ${activeSlideIdx >= state.slides.length - 1 ? "disabled" : ""}>▼</button>
      <button type="button" class="rbn-btn" id="btnDelSlide" title="Delete Slide" ${state.slides.length <= 1 ? "disabled" : ""}>🗑</button>
      <select id="selSlideTheme" class="rbn-input" title="Slide Theme">
        ${Object.entries(SLIDE_THEMES).map(([k, v]) => `<option value="${k}"${k === state.slidesTheme ? " selected" : ""}>${v.name}</option>`).join("")}
      </select>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" data-stencil="title" title="Add Title">T</button>
      <button type="button" class="rbn-btn" data-stencil="sticky" title="Add Sticky">${ico("callout")}<span class="rbn-lbl">Sticky</span></button>
      <button type="button" class="rbn-btn" data-stencil="star" title="Add Star">⭐</button>
      <button type="button" class="rbn-btn" data-stencil="arrow" title="Add Arrow">➔</button>
      <button type="button" class="rbn-btn" data-stencil="hero" title="Add Hero">🦸</button>
      ${selItem ? `<input type="color" id="inpItemBg" value="${selItem.bg && selItem.bg.startsWith("#") ? selItem.bg : "#fef3c7"}" title="Box Fill" style="width:24px;height:24px;border:2px solid #1b2a4a;border-radius:6px;flex-shrink:0;" /><button type="button" class="rbn-btn" id="btnItemWider" title="Wider">+W</button><button type="button" class="rbn-btn" id="btnItemNarrow" title="Narrower">-W</button><button type="button" class="rbn-btn is-danger" id="btnDelItem" title="Delete Item">✕</button>` : ""}
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn is-gold" id="btnPresentMode" title="Present Fullscreen">${ico("present")}<span class="rbn-lbl">Present</span></button>
      <button type="button" class="rbn-btn is-primary" id="btnExportPptx" title="Save .pptx">${ico("save")}<span class="rbn-lbl">Save</span></button>
      <label class="rbn-btn" title="Open .pptx">${ico("open")}<span class="rbn-lbl">Open</span><input type="file" id="inpOpenPptx" accept=".pptx" hidden /></label>
      <button type="button" class="rbn-btn" id="btnPrintSlides" title="Print Slides">${ico("print")}<span class="rbn-lbl">Print</span></button>
    `;
  }
  return `
    <input id="dbFileName" class="rbn-input" type="text" value="${esc(state.dbTitle || "Family_Quest_DB")}" style="width:124px;" title="Database Name" />
    <button type="button" class="rbn-btn${baseSubView === "tables" ? " is-primary" : ""}" data-base-view="tables" title="Tables">${ico("table")}<span class="rbn-lbl">Tables</span></button>
    <button type="button" class="rbn-btn${baseSubView === "sql" ? " is-primary" : ""}" data-base-view="sql" title="SQL Studio">${ico("sql")}<span class="rbn-lbl">SQL</span></button>
    <button type="button" class="rbn-btn${baseSubView === "form" ? " is-primary" : ""}" data-base-view="form" title="Data Entry Form">${ico("writer")}<span class="rbn-lbl">Form</span></button>
    <button type="button" class="rbn-btn${baseSubView === "report" ? " is-primary" : ""}" data-base-view="report" title="Printable Report">${ico("chart")}<span class="rbn-lbl">Report</span></button>
    <span class="office-divider"></span>
    <button type="button" class="rbn-btn" id="btnPyodideSqlite" title="Pyodide SQLite3">🐍<span class="rbn-lbl">${pyodideStatus === "ready" ? "SQLite✓" : pyodideStatus === "loading" ? "..." : "SQLite"}</span></button>
    <button type="button" class="rbn-btn is-primary" id="btnExportSql" title="Save .sql">${ico("save")}<span class="rbn-lbl">Save</span></button>
    <label class="rbn-btn" title="Open .sql">${ico("open")}<span class="rbn-lbl">Open</span><input type="file" id="inpOpenSql" accept=".sql,.txt" hidden /></label>
    <button type="button" class="rbn-btn is-gold" id="btnPrintBase" title="Print Report">${ico("print")}<span class="rbn-lbl">Print</span></button>
  `;
}

function render() {
  const totalStars = state.profiles?.[0]?.totalStars || 0;
  const doneCount = (state.completedMissionIds || []).length;

  appEl.innerHTML = `
    <header class="office-dock no-print">
      <div class="office-topbar">
        <div class="office-tabs">
          <button type="button" class="office-tab${state.activeApp === "writer" ? " is-active" : ""}" data-switch-app="writer" title="Writer (.docx)">${ico("writer")}<span>Writer</span><span class="tab-ext"> (.docx)</span></button>
          <button type="button" class="office-tab${state.activeApp === "sheets" ? " is-active" : ""}" data-switch-app="sheets" title="Sheets (.xlsx)">${ico("sheets")}<span>Sheets</span><span class="tab-ext"> (.xlsx)</span></button>
          <button type="button" class="office-tab${state.activeApp === "slides" ? " is-active" : ""}" data-switch-app="slides" title="Slides (.pptx)">${ico("slides")}<span>Slides</span><span class="tab-ext"> (.pptx)</span></button>
          <button type="button" class="office-tab${state.activeApp === "base" ? " is-active" : ""}" data-switch-app="base" title="Base (.sql)">${ico("base")}<span>Base</span><span class="tab-ext"> (.sql)</span></button>
        </div>
        <div class="office-utils">
          <button type="button" class="office-util-btn" id="btnToggleMissions" title="Guided Missions">${ico("missions")}<span>${doneCount}/${MISSIONS.length}</span></button>
          <span class="office-star-badge" title="Total Stars">★${totalStars}</span>
          <a class="office-util-btn" href="./docs/index.html" target="_blank" rel="noopener" title="Help & Documentation">${ico("help")}<span class="util-lbl">Docs</span></a>
          <button type="button" class="office-util-btn" id="btnResetDemo" title="Reset Templates">${ico("reset")}</button>
        </div>
      </div>
      <div class="office-ribbon" id="officeRibbon">
        ${renderDockedRibbon()}
      </div>
    </header>

    <div class="office-layout${state.showMissions ? "" : " missions-collapsed"}">
      <main>
        ${state.activeApp === "writer" ? renderWriterWorkspace() : state.activeApp === "sheets" ? renderSheetsWorkspace() : state.activeApp === "slides" ? renderSlidesWorkspace() : renderBaseWorkspace()}
      </main>
      ${renderMissionsPanel()}
    </div>
  `;

  bindEvents();
}

function bindEvents() {
  appEl.querySelectorAll("[data-switch-app]").forEach((b) => b.addEventListener("click", () => { state.activeApp = b.dataset.switchApp; selectedSlideItemId = null; persist(true); }));
  appEl.querySelector("#btnToggleMissions")?.addEventListener("click", () => { state.showMissions = !state.showMissions; persist(true); });
  appEl.querySelector("#btnResetDemo")?.addEventListener("click", () => {
    const keepMissions = state.completedMissionIds, keepFlags = state.flags;
    state = { ...defaultOfficeState(), activeApp: state.activeApp, completedMissionIds: keepMissions, flags: keepFlags };
    persist(true);
    showToast("↺ Starter templates restored!");
  });

  // WRITER
  const editor = appEl.querySelector("#writerEditor");
  if (editor) {
    appEl.querySelector("#writerFileName")?.addEventListener("input", (e) => { state.writerTitle = e.target.value; persist(false); });
    appEl.querySelector("#selWriterFont")?.addEventListener("change", (e) => { state.writerFont = e.target.value; persist(true); });
    appEl.querySelector("#selWriterSize")?.addEventListener("change", (e) => { state.writerSize = e.target.value; persist(true); });
    appEl.querySelector("#selWriterMargin")?.addEventListener("change", (e) => { state.writerMargin = e.target.value; persist(true); });
    const syncWriter = () => {
      state.writerHtml = editor.innerHTML;
      const plain = editor.innerText.trim();
      const words = plain ? plain.split(/\s+/).length : 0;
      const stEl = appEl.querySelector("#writerStats");
      if (stEl) stEl.textContent = `Words: ${words} · Characters: ${plain.length}`;
      persist(false);
    };
    editor.addEventListener("input", syncWriter);
    appEl.querySelectorAll("[data-cmd]").forEach((btn) => btn.addEventListener("click", () => { editor.focus(); document.execCommand(btn.dataset.cmd, false, btn.dataset.val || null); syncWriter(); }));
    appEl.querySelector("#writerColor")?.addEventListener("input", (e) => { editor.focus(); document.execCommand("foreColor", false, e.target.value); syncWriter(); });
    appEl.querySelector("#writerHiColor")?.addEventListener("input", (e) => { editor.focus(); document.execCommand("hiliteColor", false, e.target.value); syncWriter(); });
    appEl.querySelector("#btnInsertTable")?.addEventListener("click", () => { editor.insertAdjacentHTML("beforeend", `<table><tr><th>Topic</th><th>Notes</th><th>Status</th></tr><tr><td>Item 1</td><td>Details...</td><td>Done</td></tr><tr><td>Item 2</td><td>Details...</td><td>Next</td></tr></table><p></p>`); syncWriter(); });
    appEl.querySelector("#btnInsertCallout")?.addEventListener("click", () => { editor.insertAdjacentHTML("beforeend", `<div class="writer-stencil" data-stencil="callout">💡 Key Takeaway: Write your big idea here!</div><p></p>`); syncWriter(); });
    appEl.querySelector("#btnInsertSticker")?.addEventListener("click", () => { editor.insertAdjacentHTML("beforeend", `<div class="writer-stencil" data-stencil="sticker" style="display:flex;align-items:center;gap:10px;background:#fef3c7;border-color:#d97706;"><img src="./assets/sprites/heroes/june.png" width="44" height="44" style="image-rendering:pixelated;" /><span>⭐ Great Work! Keep writing!</span></div><p></p>`); syncWriter(); });
    appEl.querySelector("#btnExportDocx")?.addEventListener("click", () => {
      downloadBlob(exportDocx(state.writerHtml), `${(state.writerTitle || "document").replace(/[^a-z0-9_-]/gi, "_")}.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      state.flags.exportedDocx = true; persist(true); showToast("💾 Exported .docx file!");
    });
    appEl.querySelector("#inpOpenDocx")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0]; if (!file) return;
      try { state.writerHtml = await importDocx(await file.arrayBuffer()); state.writerTitle = file.name.replace(/\.docx$/i, ""); persist(true); showToast(`📂 Opened ${file.name}!`); }
      catch (err) { showToast(`⚠️ ${err.message}`); }
    });
    appEl.querySelector("#btnPrintDoc")?.addEventListener("click", () => window.print());
  }

  // SHEETS
  const fBar = appEl.querySelector("#formulaBar");
  if (fBar) {
    const sheet = getCurSheet();
    appEl.querySelector("#sheetFileName")?.addEventListener("input", (e) => { state.sheetTitle = e.target.value; persist(false); });
    const updateCellVal = (ref, val) => { sheet.cells[ref] = val; persist(true); };
    fBar.addEventListener("keydown", (e) => { if (e.key === "Enter") updateCellVal(activeCell, fBar.value); });
    fBar.addEventListener("blur", () => { if ((sheet.cells[activeCell] ?? "") !== fBar.value) updateCellVal(activeCell, fBar.value); });
    appEl.querySelectorAll("[data-cell-input]").forEach((inp) => {
      const ref = inp.dataset.cellInput;
      inp.addEventListener("focus", () => { if (activeCell !== ref) { activeCell = ref; render(); appEl.querySelector(`[data-cell-input="${ref}"]`)?.focus(); } });
      inp.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); updateCellVal(ref, inp.value); } });
      inp.addEventListener("blur", () => { if (ref === activeCell && (sheet.cells[ref] ?? "") !== inp.value) updateCellVal(ref, inp.value); });
    });
    const toggleFmt = (key, val) => {
      if (!sheet.formats) sheet.formats = {};
      const cur = sheet.formats[activeCell] || {};
      sheet.formats[activeCell] = { ...cur, [key]: val !== undefined ? (cur[key] === val ? "" : val) : !cur[key] };
      persist(true);
    };
    appEl.querySelector("#btnCellBold")?.addEventListener("click", () => toggleFmt("bold"));
    appEl.querySelector("#btnCellCurrency")?.addEventListener("click", () => toggleFmt("currency"));
    appEl.querySelector("#btnCellPercent")?.addEventListener("click", () => toggleFmt("percent"));
    appEl.querySelector("#btnCellFill")?.addEventListener("click", () => toggleFmt("bg", "#fef3c7"));
    appEl.querySelector("#btnSortAZ")?.addEventListener("click", () => {
      const dataRows = [];
      for (let r = 2; r <= ROWS; r++) {
        const a = String(sheet.cells[`A${r}`] || "").trim();
        if (a && a.toLowerCase() !== "total") {
          dataRows.push({ r, vals: COLS.map((c) => sheet.cells[`${c}${r}`] ?? "") });
        }
      }
      const sorted = [...dataRows].sort((x, y) => String(x.vals[0]).localeCompare(String(y.vals[0])));
      dataRows.forEach((slot, i) => COLS.forEach((c, ci) => { sheet.cells[`${c}${slot.r}`] = sorted[i].vals[ci]; }));
      persist(true);
      showToast("↕ Sorted rows A→Z!");
    });
    appEl.querySelector("#btnTogglePivot")?.addEventListener("click", () => { showPivot = !showPivot; render(); });
    appEl.querySelector("#selPivotGroup")?.addEventListener("change", (e) => { pivotGroupCol = e.target.value; render(); });
    appEl.querySelector("#selPivotVal")?.addEventListener("change", (e) => { pivotValCol = e.target.value; render(); });
    appEl.querySelector("#selPivotAgg")?.addEventListener("change", (e) => { pivotAgg = e.target.value; render(); });
    appEl.querySelectorAll("[data-chart-type]").forEach((b) => b.addEventListener("click", () => { state.chartType = b.dataset.chartType; persist(true); }));
    appEl.querySelector("#btnFxList")?.addEventListener("click", () => {
      modalRoot.innerHTML = `<div class="modal-backdrop" id="fxB"><div class="modal-card" style="max-width:520px;"><div class="section-head"><h2>ƒx Supported Formulas (32+)</h2><button type="button" class="btn btn-sm" id="btnCloseFx">✕ Close</button></div><div style="font-family:var(--font-mono);font-size:12.5px;line-height:1.7;text-align:left;">
        <strong>Math & Stats:</strong> SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, MEDIAN, PRODUCT, ROUND, ROUNDUP, ROUNDDOWN, ABS, SQRT, POWER, MOD, INT, PI<br/>
        <strong>Conditional & Logic:</strong> IF, AND, OR, NOT, IFERROR, SUMIF, COUNTIF, AVERAGEIF<br/>
        <strong>Text:</strong> CONCAT, UPPER, LOWER, TRIM, LEN, LEFT, RIGHT, MID<br/>
        <strong>Lookup & Finance:</strong> VLOOKUP, INDEX, MATCH, PMT, FV<br/>
        <strong>Cross-Sheet:</strong> <code>=Sales!B6</code> · <code>=SUM(Sales!B2:B5)</code>
      </div></div></div>`;
      modalRoot.querySelector("#btnCloseFx")?.addEventListener("click", () => { modalRoot.innerHTML = ""; });
      modalRoot.querySelector("#fxB")?.addEventListener("click", (e) => { if (e.target.id === "fxB") modalRoot.innerHTML = ""; });
    });
    appEl.querySelectorAll("[data-fn]").forEach((b) => b.addEventListener("click", () => updateCellVal(activeCell, b.dataset.fn)));
    appEl.querySelectorAll("[data-sheet-tab]").forEach((b) => b.addEventListener("click", () => { state.activeSheetIdx = Number(b.dataset.sheetTab); activeCell = "A1"; persist(true); }));
    appEl.querySelector("#btnAddSheet")?.addEventListener("click", () => {
      const n = state.sheets.length + 1;
      state.sheets.push({ name: `Sheet${n}`, cells: { A1: "Item", B1: "Value" }, formats: {} });
      state.activeSheetIdx = state.sheets.length - 1;
      persist(true);
    });
    appEl.querySelector("#btnDelSheet")?.addEventListener("click", () => {
      if (state.sheets.length <= 1) return;
      state.sheets.splice(state.activeSheetIdx, 1);
      state.activeSheetIdx = Math.max(0, state.activeSheetIdx - 1);
      persist(true);
    });
    appEl.querySelector("#btnExportXlsx")?.addEventListener("click", () => {
      const bytes = exportXlsx(state.sheets, (ref, _f, sCells) => evaluateCell(ref, sCells, new Set(), state.sheets));
      downloadBlob(bytes, `${(state.sheetTitle || "workbook").replace(/[^a-z0-9_-]/gi, "_")}.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      state.flags.exportedXlsx = true; persist(true); showToast("💾 Exported multi-sheet .xlsx!");
    });
    appEl.querySelector("#inpOpenXlsx")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0]; if (!file) return;
      try { state.sheets = await importXlsxWorkbook(await file.arrayBuffer()); state.activeSheetIdx = 0; state.sheetTitle = file.name.replace(/\.xlsx$/i, ""); persist(true); showToast(`📂 Opened ${file.name} (${state.sheets.length} sheet(s))!`); }
      catch (err) { showToast(`⚠️ ${err.message}`); }
    });
    appEl.querySelector("#btnPrintSheet")?.addEventListener("click", () => window.print());
  }

  // SLIDES
  const stage = appEl.querySelector("#slideStage");
  if (stage) {
    appEl.querySelector("#slidesFileName")?.addEventListener("input", (e) => { state.slidesTitle = e.target.value; persist(false); });
    appEl.querySelector("#btnAddSlide")?.addEventListener("click", () => {
      state.slides.push({ id: `s_${Date.now()}`, items: [{ id: `i_${Date.now()}`, kind: "title", text: `Slide ${state.slides.length + 1} Title`, x: 10, y: 15, w: 80, h: 22, bg: "#dbeafe", color: "#1b2a4a" }] });
      activeSlideIdx = state.slides.length - 1; persist(true);
    });
    appEl.querySelector("#btnDupSlide")?.addEventListener("click", () => {
      const copy = JSON.parse(JSON.stringify(state.slides[activeSlideIdx]));
      copy.id = `s_${Date.now()}`;
      state.slides.splice(activeSlideIdx + 1, 0, copy);
      activeSlideIdx += 1; persist(true);
    });
    appEl.querySelector("#btnMoveSlideUp")?.addEventListener("click", () => {
      if (activeSlideIdx <= 0) return;
      [state.slides[activeSlideIdx - 1], state.slides[activeSlideIdx]] = [state.slides[activeSlideIdx], state.slides[activeSlideIdx - 1]];
      activeSlideIdx -= 1; persist(true);
    });
    appEl.querySelector("#btnMoveSlideDown")?.addEventListener("click", () => {
      if (activeSlideIdx >= state.slides.length - 1) return;
      [state.slides[activeSlideIdx + 1], state.slides[activeSlideIdx]] = [state.slides[activeSlideIdx], state.slides[activeSlideIdx + 1]];
      activeSlideIdx += 1; persist(true);
    });
    appEl.querySelector("#btnDelSlide")?.addEventListener("click", () => { if (state.slides.length <= 1) return; state.slides.splice(activeSlideIdx, 1); activeSlideIdx = Math.max(0, activeSlideIdx - 1); persist(true); });
    appEl.querySelector("#selSlideTheme")?.addEventListener("change", (e) => { state.slidesTheme = e.target.value; state.flags.changedTheme = true; persist(true); });
    appEl.querySelectorAll("[data-slide-idx]").forEach((b) => b.addEventListener("click", () => { activeSlideIdx = Number(b.dataset.slideIdx); selectedSlideItemId = null; render(); }));
    const STENCILS = {
      title: { kind: "title", text: "New Heading", x: 15, y: 12, w: 70, h: 20, bg: "#fef3c7", color: "#1b2a4a", isStencil: true },
      sticky: { kind: "sticky", text: "📝 Quick Note!", x: 60, y: 20, w: 30, h: 28, bg: "#fde047", color: "#1b2a4a", isStencil: true },
      star: { kind: "star", text: "⭐ Key Idea!", x: 35, y: 40, w: 28, h: 22, bg: "#fef08a", color: "#92400e", isStencil: true },
      arrow: { kind: "arrow", text: "➔ Next Step", x: 25, y: 65, w: 32, h: 16, bg: "#bfdbfe", color: "#1e3a8a", isStencil: true },
      hero: { kind: "hero", text: "", img: "./assets/sprites/heroes/erica.png", x: 72, y: 58, w: 18, h: 32, bg: "transparent", isStencil: true }
    };
    appEl.querySelectorAll("[data-stencil]").forEach((b) => b.addEventListener("click", () => {
      const item = { ...STENCILS[b.dataset.stencil], id: `st_${Date.now()}_${Math.floor(Math.random() * 999)}` };
      state.slides[activeSlideIdx].items.push(item); selectedSlideItemId = item.id; persist(true);
    }));
    const getSelItem = () => (state.slides[activeSlideIdx].items || []).find((x) => x.id === selectedSlideItemId);
    appEl.querySelector("#inpItemBg")?.addEventListener("input", (e) => { const it = getSelItem(); if (it) { it.bg = e.target.value; persist(true); } });
    appEl.querySelector("#btnItemWider")?.addEventListener("click", () => { const it = getSelItem(); if (it) { it.w = Math.min(96, it.w + 8); persist(true); } });
    appEl.querySelector("#btnItemNarrow")?.addEventListener("click", () => { const it = getSelItem(); if (it) { it.w = Math.max(14, it.w - 8); persist(true); } });
    appEl.querySelector("#btnDelItem")?.addEventListener("click", () => { state.slides[activeSlideIdx].items = state.slides[activeSlideIdx].items.filter((x) => x.id !== selectedSlideItemId); selectedSlideItemId = null; persist(true); });
    appEl.querySelector("#btnPresentMode")?.addEventListener("click", openPresentOverlay);
    appEl.querySelector("#btnExportPptx")?.addEventListener("click", () => {
      downloadBlob(exportPptx(state.slides), `${(state.slidesTitle || "presentation").replace(/[^a-z0-9_-]/gi, "_")}.pptx`, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
      state.flags.exportedPptx = true; persist(true); showToast("💾 Exported .pptx presentation!");
    });
    appEl.querySelector("#inpOpenPptx")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0]; if (!file) return;
      try { state.slides = await importPptx(await file.arrayBuffer()); activeSlideIdx = 0; state.slidesTitle = file.name.replace(/\.pptx$/i, ""); persist(true); showToast(`📂 Opened ${file.name}!`); }
      catch (err) { showToast(`⚠️ ${err.message}`); }
    });
    appEl.querySelector("#btnPrintSlides")?.addEventListener("click", () => window.print());
    stage.querySelectorAll("[data-item-id]").forEach((el) => {
      const id = el.dataset.itemId;
      el.addEventListener("pointerdown", (e) => {
        selectedSlideItemId = id;
        if (e.target.tagName === "TEXTAREA") return;
        e.preventDefault();
        const rect = stage.getBoundingClientRect();
        const item = state.slides[activeSlideIdx].items.find((x) => x.id === id);
        if (!item) return;
        const sx = e.clientX, sy = e.clientY, ox = item.x, oy = item.y;
        const onMove = (ev) => {
          item.x = Math.max(0, Math.min(100 - item.w, ox + ((ev.clientX - sx) / rect.width) * 100));
          item.y = Math.max(0, Math.min(100 - item.h, oy + ((ev.clientY - sy) / rect.height) * 100));
          el.style.left = `${item.x}%`; el.style.top = `${item.y}%`;
        };
        const onUp = () => { window.removeEventListener("pointermove", onMove); window.removeEventListener("pointerup", onUp); persist(true); };
        window.addEventListener("pointermove", onMove); window.addEventListener("pointerup", onUp);
      });
    });
    stage.querySelectorAll("[data-item-text]").forEach((ta) => ta.addEventListener("input", () => {
      const item = state.slides[activeSlideIdx].items.find((x) => x.id === ta.dataset.itemText);
      if (item) { item.text = ta.value; persist(false); }
    }));
  }

  // BASE
  if (state.activeApp === "base") {
    appEl.querySelector("#dbFileName")?.addEventListener("input", (e) => { state.dbTitle = e.target.value; persist(false); });
    appEl.querySelectorAll("[data-base-view]").forEach((b) => b.addEventListener("click", () => { baseSubView = b.dataset.baseView; render(); }));
    appEl.querySelectorAll("[data-db-table]").forEach((b) => b.addEventListener("click", () => { activeTableName = b.dataset.dbTable; render(); }));
    appEl.querySelectorAll("[data-del-row]").forEach((b) => b.addEventListener("click", () => { state.db.tables[activeTableName].rows.splice(Number(b.dataset.delRow), 1); persist(true); }));
    appEl.querySelector("#btnNewTable")?.addEventListener("click", () => {
      const name = `notes_${Object.keys(state.db.tables).length + 1}`;
      runSql(state.db, `CREATE TABLE ${name} (id INTEGER, title TEXT, rating INTEGER); INSERT INTO ${name} (id, title, rating) VALUES (1, 'First Note', 5);`);
      activeTableName = name; persist(true); showToast(`📋 Created table "${name}"!`);
    });
    appEl.querySelector("#qbTable")?.addEventListener("change", (e) => { qbTable = e.target.value; render(); });
    appEl.querySelector("#qbCol")?.addEventListener("change", (e) => { qbFilterCol = e.target.value; });
    appEl.querySelector("#qbOp")?.addEventListener("change", (e) => { qbFilterOp = e.target.value; });
    appEl.querySelector("#qbVal")?.addEventListener("input", (e) => { qbFilterVal = e.target.value; });
    appEl.querySelector("#qbOrder")?.addEventListener("change", (e) => { qbOrderCol = e.target.value; });
    appEl.querySelector("#btnBuildSql")?.addEventListener("click", () => {
      const isNum = qbFilterVal !== "" && Number.isFinite(Number(qbFilterVal));
      const rhs = isNum ? qbFilterVal : `'${qbFilterVal.replace(/'/g, "''")}'`;
      const wherePart = qbFilterVal.trim() ? ` WHERE ${qbFilterCol} ${qbFilterOp} ${rhs}` : "";
      state.dbSql = `SELECT * FROM ${qbTable}${wherePart} ORDER BY ${qbOrderCol} DESC;`;
      try {
        lastSqlResult = runSql(state.db, state.dbSql);
        if (wherePart) state.flags.ranWhereSql = true;
        persist(true);
      } catch (err) {
        lastSqlResult = { columns: [], rows: [], message: `⚠️ ${err.message}` };
        render();
      }
    });
    appEl.querySelectorAll("[data-sql-preset]").forEach((b) => b.addEventListener("click", () => { state.dbSql = b.dataset.sqlPreset; render(); }));
    appEl.querySelector("#sqlInput")?.addEventListener("input", (e) => { state.dbSql = e.target.value; });
    appEl.querySelector("#btnRunSql")?.addEventListener("click", () => {
      const sql = appEl.querySelector("#sqlInput")?.value || state.dbSql || "";
      state.dbSql = sql;
      try {
        lastSqlResult = runSql(state.db, sql);
        if (/\bWHERE\b/i.test(sql)) state.flags.ranWhereSql = true;
        if (/\bJOIN\b/i.test(sql)) state.flags.ranJoinSql = true;
        if (/\bGROUP\s+BY\b/i.test(sql)) state.flags.ranGroupSql = true;
        persist(true);
      } catch (err) {
        lastSqlResult = { columns: [], rows: [], message: `⚠️ SQL Error: ${err.message}` };
        render();
      }
    });
    appEl.querySelector("#selFormTable")?.addEventListener("change", (e) => { activeTableName = e.target.value; render(); });
    appEl.querySelector("#dbEntryForm")?.addEventListener("submit", (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const tbl = state.db.tables[activeTableName];
      const row = {};
      for (const c of tbl.columns) { const v = fd.get(c.name); row[c.name] = c.type === "INTEGER" || c.type === "REAL" ? Number(v) : String(v ?? ""); }
      tbl.rows.push(row); state.flags.addedDbRow = true; baseSubView = "tables"; persist(true);
      showToast(`➕ Added record to "${activeTableName}"!`);
    });
    appEl.querySelector("#selReportSrc")?.addEventListener("change", (e) => { reportSource = e.target.value; render(); });
    appEl.querySelector("#btnPyodideSqlite")?.addEventListener("click", async () => {
      if (pyodideStatus !== "offline") return;
      pyodideStatus = "loading"; render();
      try {
        const mod = await import("https://cdn.jsdelivr.net/pyodide/v0.27.5/full/pyodide.mjs");
        pyodideInstance = await mod.loadPyodide();
        await pyodideInstance.runPythonAsync("import sqlite3\nconn = sqlite3.connect(':memory:')");
        pyodideStatus = "ready"; showToast("🐍 Pyodide SQLite3 engine loaded!");
      } catch { pyodideStatus = "offline"; showToast("⚡ Using built-in offline SQL engine!"); }
      render();
    });
    appEl.querySelector("#btnExportSql")?.addEventListener("click", () => {
      downloadBlob(new TextEncoder().encode(exportSqlScript(state.db)), `${(state.dbTitle || "database").replace(/[^a-z0-9_-]/gi, "_")}.sql`, "application/sql");
      state.flags.exportedSql = true; persist(true); showToast("💾 Exported .sql script!");
    });
    appEl.querySelector("#inpOpenSql")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0]; if (!file) return;
      try { state.db = importSqlScript(await file.text()); state.dbTitle = file.name.replace(/\.sql$/i, ""); activeTableName = Object.keys(state.db.tables)[0] || "heroes"; persist(true); showToast(`📂 Loaded ${file.name}!`); }
      catch (err) { showToast(`⚠️ ${err.message}`); }
    });
    appEl.querySelector("#btnPrintBase")?.addEventListener("click", () => { baseSubView = "report"; render(); setTimeout(() => window.print(), 80); });
  }
}

render();
