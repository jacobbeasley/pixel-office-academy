import { loadOfficeState, saveOfficeState, defaultOfficeState } from "./storage.js";
import { MISSIONS } from "./missions.js";
import { evaluateCell, computePivotTable } from "./formula-engine.js";
import { exportDocx, importDocx } from "./ooxml/docx.js";
import { exportXlsx, importXlsxWorkbook } from "./ooxml/xlsx.js";
import { exportPptx, importPptx } from "./ooxml/pptx.js";
import { runSql, exportSqlScript, importSqlScript, exportTableCsv, createStarterDatabase } from "./sql-engine.js";
import {
  parseDelimitedText,
  sanitizeIdentifier,
  buildDraftFromMatrix,
  buildDraftFromJson,
  parseXlsxToMatrices,
  materializeImportedTable,
  exportDatabaseToXlsx,
  computeDashboardMetric
} from "./data-io.js";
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
let baseSubView = "tables"; // tables | design | sql | form | report | dashboard
let activeTableName = "heroes";
let dbSearch = "";
let dbSortCol = "";
let dbSortAsc = true;
let formRecordIdx = -1; // -1 = New Record mode, 0..n-1 = Editing existing record
let reportSource = "join"; // join | table:<name>
let dashDraft = { type: "bar", title: "", table: "quests", groupCol: "world", valueCol: "stars", agg: "SUM", color: "#0f766e" };
let ribbonTab = "home";
let writerInTable = false;
let lastWriterCell = null;
let showMissions = true; // Session-only: always reappears on page refresh!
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
  if (!showMissions) return "";
  const doneSet = new Set(state.completedMissionIds || []);
  const appMissions = MISSIONS.filter((m) => m.app === state.activeApp);
  const appDone = appMissions.filter((m) => doneSet.has(m.id)).length;
  return `
    <aside class="pixel-panel missions-aside" style="padding:12px;">
      <div class="section-head" style="margin-bottom:8px;">
        <h2 style="font-size:14px;margin:0;">🎓 Guided Missions (${appDone}/${appMissions.length})</h2>
        <button type="button" class="btn btn-sm" id="btnDismissMissions" title="Hide Guided Missions for this session" style="padding:2px 6px;font-size:11px;">✕</button>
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
      <div class="no-print" style="margin-top:12px;padding-top:10px;border-top:2px dashed #cbd5e1;text-align:center;font-family:var(--font-mono);font-size:11px;color:var(--ink-muted);">
        Apache-2.0 · © 2026 Jacob Beasley<br/>
        <a href="https://github.com/jacobbeasley/pixel-office-academy" target="_blank" rel="noopener" style="color:var(--ink);font-weight:900;">🐙 GitHub Repo</a>
      </div>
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
        <table class="sheet-table is-resizable" id="mainSheetTable">
          <colgroup>
            <col style="width:42px;" />
            ${COLS.map((c) => `<col data-col-size="${c}" style="width:${sheet.colWidths?.[c] || 110}px;" />`).join("")}
          </colgroup>
          <thead><tr><th>#</th>${COLS.map((c) => `<th>${c}<span class="col-resizer no-print" data-col-resize="${c}" title="Drag to resize column (double-click to reset)"></span></th>`).join("")}</tr></thead>
          <tbody>
            ${Array.from({ length: ROWS }, (_, rIdx) => {
              const r = rIdx + 1;
              const rh = sheet.rowHeights?.[r] || 30;
              return `<tr data-row-num="${r}" style="height:${rh}px;"><th>${r}<span class="row-resizer no-print" data-row-resize="${r}" title="Drag to resize row (double-click to reset)"></span></th>${COLS.map((c) => {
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
    <div class="slides-editor-grid">
      <div class="slide-filmstrip no-print">
        <div style="font-family:var(--font-mono);font-size:11px;font-weight:900;color:var(--ink-muted);text-transform:uppercase;letter-spacing:0.04em;">Slides (${state.slides.length})</div>
        ${state.slides.map((sl, idx) => `<button type="button" class="slide-thumb${idx === activeSlideIdx ? " is-active" : ""}" data-slide-idx="${idx}"><strong>#${idx + 1}</strong> ${esc((sl.items?.[0]?.text || `Slide ${idx + 1}`).slice(0, 22))}</button>`).join("")}
      </div>
      <div class="slide-stage-wrap">
        <div id="slideStage" class="slide-stage" style="background:${theme.bg};color:${theme.ink};">
          ${(slide.items || []).map((it) => {
            const sel = it.id === selectedSlideItemId;
            const fontSz = it.kind === "title" ? "clamp(18px,3vw,26px)" : it.kind === "star" ? "clamp(20px,3.2vw,28px)" : "clamp(13px,2vw,16px)";
            return `<div class="slide-item${sel ? " is-selected" : ""}" data-item-id="${it.id}" style="left:${it.x}%;top:${it.y}%;width:${it.w}%;height:${it.h}%;background:${it.bg || "transparent"};color:${it.color || theme.ink};font-size:${fontSz};">
              <div class="slide-drag-handle no-print" data-drag-handle="${it.id}" title="Drag to move · Tap to select">⋮⋮</div>
              ${it.img ? `<img src="${it.img}" alt="" style="max-height:100%;image-rendering:pixelated;pointer-events:none;" />` : `<textarea class="slide-item-edit" data-item-text="${it.id}">${esc(it.text)}</textarea>`}
            </div>`;
          }).join("")}
        </div>
      </div>
    </div>
  `;
}

function openNewTableModal() {
  let draftCols = [
    { name: "id", type: "INTEGER", pk: true, notNull: true, fk: "" },
    { name: "title", type: "TEXT", pk: false, notNull: true, fk: "" },
    { name: "notes", type: "TEXT", pk: false, notNull: false, fk: "" }
  ];
  let draftName = `table_${Object.keys(state.db.tables).length + 1}`;
  const fkChoices = Object.entries(state.db.tables).flatMap(([t, tb]) =>
    tb.columns.filter((c) => c.pk || c.name === "id").map((c) => `${t}.${c.name}`)
  );

  function drawModal() {
    modalRoot.innerHTML = `
      <div class="modal-backdrop" id="newTblBackdrop">
        <div class="modal-card" style="max-width:560px;">
          <div class="section-head">
            <h2>🛠️ Create New Table Schema</h2>
            <button type="button" class="btn btn-sm" id="btnCloseNewTbl">✕ Close</button>
          </div>
          <label style="font-family:var(--font-mono);font-size:12px;font-weight:900;display:block;margin-bottom:8px;">
            Table Name (letters, numbers, underscore):
            <input id="inpNewTblName" class="pixel-input" type="text" value="${esc(draftName)}" style="width:100%;margin-top:4px;padding:6px 8px;box-sizing:border-box;" />
          </label>
          <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin:8px 0 6px;">Columns & Data Types:</div>
          <div style="display:flex;flex-direction:column;gap:6px;max-height:240px;overflow-y:auto;margin-bottom:10px;">
            ${draftCols.map((c, idx) => `
              <div style="display:flex;gap:5px;align-items:center;flex-wrap:wrap;background:#f8fafc;border:2px solid #cbd5e1;border-radius:8px;padding:5px;">
                <input data-dc-name="${idx}" class="pixel-input" type="text" value="${esc(c.name)}" placeholder="col_name" style="width:105px;padding:3px 6px;font-size:12px;" />
                <select data-dc-type="${idx}" class="pixel-input" style="padding:3px 5px;font-size:12px;">
                  ${["INTEGER", "TEXT", "REAL", "DATE", "BOOLEAN"].map((tp) => `<option value="${tp}"${c.type === tp ? " selected" : ""}>${tp}</option>`).join("")}
                </select>
                <label style="font-size:11px;font-family:var(--font-mono);"><input type="checkbox" data-dc-pk="${idx}"${c.pk ? " checked" : ""} /> 🔑PK</label>
                <label style="font-size:11px;font-family:var(--font-mono);"><input type="checkbox" data-dc-req="${idx}"${c.notNull ? " checked" : ""} /> Req</label>
                <select data-dc-fk="${idx}" class="pixel-input" style="padding:3px 5px;font-size:11px;max-width:120px;" title="Foreign Key">
                  <option value="">No FK</option>
                  ${fkChoices.map((fc) => `<option value="${fc}"${c.fk === fc ? " selected" : ""}>🔗 ${fc}</option>`).join("")}
                </select>
                ${draftCols.length > 1 ? `<button type="button" class="btn btn-danger btn-sm" data-dc-del="${idx}" style="padding:2px 6px;">✕</button>` : ""}
              </div>
            `).join("")}
          </div>
          <div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap;">
            <button type="button" class="btn btn-sm" id="btnAddDraftCol">+ Add Column</button>
            <button type="button" class="btn btn-primary btn-sm" id="btnConfirmNewTbl">✓ Create Table</button>
          </div>
        </div>
      </div>
    `;
    modalRoot.querySelector("#btnCloseNewTbl")?.addEventListener("click", () => { modalRoot.innerHTML = ""; });
    modalRoot.querySelector("#newTblBackdrop")?.addEventListener("click", (e) => { if (e.target.id === "newTblBackdrop") modalRoot.innerHTML = ""; });
    modalRoot.querySelector("#inpNewTblName")?.addEventListener("input", (e) => { draftName = e.target.value; });
    modalRoot.querySelectorAll("[data-dc-name]").forEach((el) => el.addEventListener("input", () => { draftCols[Number(el.dataset.dcName)].name = el.value; }));
    modalRoot.querySelectorAll("[data-dc-type]").forEach((el) => el.addEventListener("change", () => { draftCols[Number(el.dataset.dcType)].type = el.value; }));
    modalRoot.querySelectorAll("[data-dc-pk]").forEach((el) => el.addEventListener("change", () => { draftCols[Number(el.dataset.dcPk)].pk = el.checked; }));
    modalRoot.querySelectorAll("[data-dc-req]").forEach((el) => el.addEventListener("change", () => { draftCols[Number(el.dataset.dcReq)].notNull = el.checked; }));
    modalRoot.querySelectorAll("[data-dc-fk]").forEach((el) => el.addEventListener("change", () => { draftCols[Number(el.dataset.dcFk)].fk = el.value; }));
    modalRoot.querySelectorAll("[data-dc-del]").forEach((el) => el.addEventListener("click", () => { draftCols.splice(Number(el.dataset.dcDel), 1); drawModal(); }));
    modalRoot.querySelector("#btnAddDraftCol")?.addEventListener("click", () => {
      draftCols.push({ name: `col_${draftCols.length + 1}`, type: "TEXT", pk: false, notNull: false, fk: "" });
      drawModal();
    });
    modalRoot.querySelector("#btnConfirmNewTbl")?.addEventListener("click", () => {
      const cleanName = draftName.trim().toLowerCase().replace(/[^a-z0-9_]/g, "_").replace(/^(\d)/, "t_$1");
      if (!cleanName) return showToast("⚠️ Enter a valid table name!");
      if (state.db.tables[cleanName]) return showToast(`⚠️ Table "${cleanName}" already exists!`);
      const cols = draftCols
        .map((c) => {
          const cn = c.name.trim().toLowerCase().replace(/[^a-z0-9_]/g, "_");
          if (!cn) return null;
          const out = { name: cn, type: c.type || "TEXT" };
          if (c.pk) out.pk = true;
          if (c.notNull) out.notNull = true;
          if (c.fk && c.fk.includes(".")) {
            const [ft, fc] = c.fk.split(".");
            out.fk = { table: ft, column: fc };
          }
          return out;
        })
        .filter(Boolean);
      if (cols.length === 0) return showToast("⚠️ Add at least one column!");
      state.db.tables[cleanName] = { columns: cols, rows: [] };
      activeTableName = cleanName;
      modalRoot.innerHTML = "";
      persist(true);
      showToast(`🛠️ Created table "${cleanName}" (${cols.length} cols)!`);
    });
  }
  drawModal();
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

  const tableBar = "";
  const leftBaseRail = `
    <aside class="base-left-rail no-print">
      <div style="font-family:var(--font-mono);font-size:11px;font-weight:900;color:var(--ink-muted);text-transform:uppercase;letter-spacing:0.04em;">Tables (${tableNames.length})</div>
      ${tableNames.map((t) => `<button type="button" class="slide-thumb${t === activeTableName ? " is-active" : ""}" data-db-table="${esc(t)}">📋 <strong>${esc(t)}</strong> <span style="opacity:0.7;">(${state.db.tables[t].rows.length})</span></button>`).join("")}
      <button type="button" class="btn btn-gold btn-sm" id="btnNewTable" style="justify-content:center;flex-shrink:0;">+ New Table</button>
    </aside>
  `;

  let bodyHtml = "";
  if (baseSubView === "tables") {
    const indexedRows = tbl.rows.map((r, idx) => ({ r, idx }));
    const q = dbSearch.trim().toLowerCase();
    let shown = q
      ? indexedRows.filter(({ r }) => tbl.columns.some((c) => String(r[c.name] ?? "").toLowerCase().includes(q)))
      : indexedRows;
    if (dbSortCol && tbl.columns.some((c) => c.name === dbSortCol)) {
      const dir = dbSortAsc ? 1 : -1;
      shown = [...shown].sort((a, b) => {
        const av = a.r[dbSortCol], bv = b.r[dbSortCol];
        const an = Number(av), bn = Number(bv);
        if (av !== "" && bv !== "" && Number.isFinite(an) && Number.isFinite(bn)) return (an - bn) * dir;
        return String(av ?? "").localeCompare(String(bv ?? "")) * dir;
      });
    }
    bodyHtml = `
      <div class="pixel-panel" style="padding:12px;">
        ${tableBar}
        <div class="no-print" style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;margin-bottom:8px;">
          <input id="dbSearchInput" class="pixel-input" type="text" value="${esc(dbSearch)}" placeholder="🔎 Search ${esc(activeTableName)}..." style="flex:1;min-width:140px;padding:4px 8px;font-size:12px;" />
          <button type="button" class="btn btn-primary btn-sm" id="btnQuickAddRow">+ Add Row</button>
          <button type="button" class="btn btn-sm" id="btnExportCsv">📄 Export CSV</button>
        </div>
        <div class="sheet-wrap">
          <table class="sheet-table">
            <thead>
              <tr>
                ${tbl.columns.map((c) => `<th data-db-sort="${esc(c.name)}" style="cursor:pointer;" title="Click to sort">${c.pk ? "🔑 " : ""}${c.fk ? "🔗 " : ""}${esc(c.name)} <span style="font-size:10px;opacity:0.7;">(${c.type})${dbSortCol === c.name ? (dbSortAsc ? " ▲" : " ▼") : ""}</span></th>`).join("")}
                <th class="no-print" style="width:44px;">Del</th>
              </tr>
            </thead>
            <tbody>
              ${shown.length === 0 ? `<tr><td colspan="${tbl.columns.length + 1}" style="padding:12px;text-align:center;color:var(--ink-muted);">No matching records. Click "+ Add Row" to insert one!</td></tr>` : shown.map(({ r, idx }) => `
                <tr>
                  ${tbl.columns.map((c) => `<td><input class="sheet-cell-input" data-db-edit-row="${idx}" data-db-edit-col="${esc(c.name)}" value="${esc(r[c.name] ?? "")}" /></td>`).join("")}
                  <td class="no-print" style="text-align:center;"><button type="button" class="btn btn-danger btn-sm" data-del-row="${idx}" style="padding:2px 6px;">✕</button></td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
        <div style="font-family:var(--font-mono);font-size:11px;color:var(--ink-muted);margin-top:6px;">
          💡 Tip: Click any cell to edit inline, click any column header to sort, or click 🛠️ Schema to customize columns &amp; keys!
        </div>
      </div>
    `;
  } else if (baseSubView === "design") {
    const fkChoices = Object.entries(state.db.tables)
      .filter(([t]) => t !== activeTableName)
      .flatMap(([t, tb]) => tb.columns.filter((c) => c.pk || c.name === "id").map((c) => `${t}.${c.name}`));
    const rels = [];
    for (const [tName, tObj] of Object.entries(state.db.tables)) {
      for (const c of tObj.columns) {
        if (c.fk?.table && c.fk?.column) rels.push(`${tName}.${c.name} ──▶ ${c.fk.table}.${c.fk.column}`);
      }
    }
    bodyHtml = `
      <div class="pixel-panel" style="padding:12px;">
        ${tableBar}
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px;">
          <strong style="font-family:var(--font-mono);font-size:13px;">🛠️ Table Schema Designer: ${esc(activeTableName)}</strong>
          <div class="hud-group">
            <button type="button" class="btn btn-primary btn-sm" id="btnSchemaAddCol">+ Add Column</button>
            ${tableNames.length > 1 ? `<button type="button" class="btn btn-danger btn-sm" id="btnDropActiveTable">🗑 Delete Table</button>` : ""}
          </div>
        </div>
        <div class="sheet-wrap">
          <table class="sheet-table">
            <thead><tr><th>Column Name</th><th>Data Type</th><th>🔑 PK</th><th>Required</th><th>🔗 Foreign Key</th><th>Drop</th></tr></thead>
            <tbody>
              ${tbl.columns.map((c, idx) => {
                const curFk = c.fk ? `${c.fk.table}.${c.fk.column}` : "";
                return `
                  <tr>
                    <td style="padding:4px;"><input class="pixel-input" data-sch-name="${idx}" value="${esc(c.name)}" style="width:110px;padding:3px 6px;font-size:12px;" /></td>
                    <td style="padding:4px;">
                      <select class="pixel-input" data-sch-type="${idx}" style="padding:3px 5px;font-size:12px;">
                        ${["INTEGER", "TEXT", "REAL", "DATE", "BOOLEAN"].map((tp) => `<option value="${tp}"${c.type === tp ? " selected" : ""}>${tp}</option>`).join("")}
                      </select>
                    </td>
                    <td style="text-align:center;"><input type="checkbox" data-sch-pk="${idx}"${c.pk ? " checked" : ""} /></td>
                    <td style="text-align:center;"><input type="checkbox" data-sch-req="${idx}"${c.notNull ? " checked" : ""} /></td>
                    <td style="padding:4px;">
                      <select class="pixel-input" data-sch-fk="${idx}" style="padding:3px 5px;font-size:11.5px;">
                        <option value="">None</option>
                        ${fkChoices.map((fc) => `<option value="${fc}"${curFk === fc ? " selected" : ""}>${fc}</option>`).join("")}
                      </select>
                    </td>
                    <td style="text-align:center;">${tbl.columns.length > 1 ? `<button type="button" class="btn btn-danger btn-sm" data-sch-drop="${idx}" style="padding:2px 6px;">✕</button>` : "—"}</td>
                  </tr>
                `;
              }).join("")}
            </tbody>
          </table>
        </div>
        <div class="pixel-panel-soft" style="padding:10px;margin-top:10px;">
          <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin-bottom:4px;">🔗 Active Table Relationships (${rels.length})</div>
          ${rels.length === 0 ? `<div style="font-size:12px;color:var(--ink-muted);">No foreign-key links yet. Pick a Foreign Key above to link two tables!</div>` : rels.map((rl) => `<div style="font-family:var(--font-mono);font-size:12.5px;font-weight:800;color:#1e40af;">• ${esc(rl)}</div>`).join("")}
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
    if (formRecordIdx >= tbl.rows.length) formRecordIdx = tbl.rows.length - 1;
    const isNew = formRecordIdx < 0;
    const curRec = isNew ? {} : tbl.rows[formRecordIdx];
    bodyHtml = `
      <div class="pixel-panel" style="padding:14px;max-width:520px;">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
          <h3 style="font-family:var(--font-mono);margin:0;">📝 Form: ${esc(activeTableName)}</h3>
          <select id="selFormTable" class="pixel-input" style="padding:4px 8px;font-size:12px;">${tableNames.map((t) => `<option value="${esc(t)}"${t === activeTableName ? " selected" : ""}>${esc(t)}</option>`).join("")}</select>
        </div>
        <div class="pixel-panel-soft" style="display:flex;justify-content:space-between;align-items:center;gap:6px;flex-wrap:wrap;padding:6px 10px;margin-bottom:10px;">
          <div class="hud-group">
            <button type="button" class="btn btn-sm" id="btnFormPrev" ${tbl.rows.length === 0 ? "disabled" : ""}>◀</button>
            <span style="font-family:var(--font-mono);font-size:12px;font-weight:900;">${isNew ? "New Record" : `Record ${formRecordIdx + 1} / ${tbl.rows.length}`}</span>
            <button type="button" class="btn btn-sm" id="btnFormNext" ${tbl.rows.length === 0 ? "disabled" : ""}>▶</button>
          </div>
          <div class="hud-group">
            <button type="button" class="btn btn-gold btn-sm" id="btnFormNew">+ New</button>
            ${!isNew ? `<button type="button" class="btn btn-danger btn-sm" id="btnFormDel">🗑</button>` : ""}
          </div>
        </div>
        <form id="dbEntryForm" style="display:flex;flex-direction:column;gap:8px;">
          ${tbl.columns.map((c) => {
            const val = curRec[c.name] ?? "";
            const fkTbl = c.fk && state.db.tables[c.fk.table];
            if (fkTbl) {
              const labelCol = fkTbl.columns.find((x) => x.type === "TEXT")?.name || c.fk.column;
              return `<label style="font-family:var(--font-mono);font-size:12px;font-weight:900;display:flex;flex-direction:column;gap:3px;">🔗 ${esc(c.name)} (${esc(c.fk.table)}.${esc(c.fk.column)}):
                <select class="pixel-input" name="${esc(c.name)}" ${c.notNull ? "required" : ""} style="padding:6px 8px;">
                  ${fkTbl.rows.map((fr) => `<option value="${esc(fr[c.fk.column])}"${String(fr[c.fk.column]) === String(val) ? " selected" : ""}>${esc(fr[c.fk.column])} — ${esc(fr[labelCol] ?? "")}</option>`).join("")}
                </select></label>`;
            }
            const inpType = c.type === "INTEGER" || c.type === "REAL" ? "number" : c.type === "DATE" ? "date" : "text";
            return `<label style="font-family:var(--font-mono);font-size:12px;font-weight:900;display:flex;flex-direction:column;gap:3px;">${c.pk ? "🔑 " : ""}${esc(c.name)} (${c.type}):<input class="pixel-input" name="${esc(c.name)}" type="${inpType}" step="${c.type === "REAL" ? "any" : "1"}" value="${esc(val)}" ${c.notNull || c.pk ? "required" : ""} style="padding:6px 8px;" /></label>`;
          }).join("")}
          <button type="submit" class="btn btn-primary" style="margin-top:6px;justify-content:center;">${isNew ? `➕ Add Record to "${esc(activeTableName)}"` : `💾 Update Record #${formRecordIdx + 1}`}</button>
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

  if (baseSubView === "dashboard") {
    const widgets = ensureDashboards();
    if (!state.db.tables[dashDraft.table]) dashDraft.table = tableNames[0];
    const dTbl = state.db.tables[dashDraft.table];
    const dCols = dTbl.columns.map((c) => c.name);
    if (!dCols.includes(dashDraft.groupCol)) dashDraft.groupCol = dCols[0] || "";
    if (!dCols.includes(dashDraft.valueCol)) dashDraft.valueCol = dCols[dCols.length - 1] || dCols[0] || "";

    bodyHtml = `
      <div class="pixel-panel" style="padding:12px;">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
          <strong style="font-family:var(--font-mono);font-size:14px;">📈 Interactive Dashboard: ${esc(state.dbTitle || "Database")}</strong>
          <button type="button" class="btn btn-gold btn-sm no-print" id="btnPrintDash">🖨️ Print Dashboard</button>
        </div>

        <div class="pixel-panel-soft no-print" style="padding:10px;margin-bottom:12px;">
          <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin-bottom:6px;">➕ Add Dashboard Widget</div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">
            <select id="dwType" class="pixel-input" style="padding:4px 6px;font-size:12px;">
              <option value="kpi"${dashDraft.type === "kpi" ? " selected" : ""}>KPI Card</option>
              <option value="bar"${dashDraft.type === "bar" ? " selected" : ""}>Bar Chart</option>
              <option value="line"${dashDraft.type === "line" ? " selected" : ""}>Line Chart</option>
              <option value="pie"${dashDraft.type === "pie" ? " selected" : ""}>Pie Chart</option>
              <option value="table"${dashDraft.type === "table" ? " selected" : ""}>Top-N Table</option>
            </select>
            <input id="dwTitle" class="pixel-input" type="text" value="${esc(dashDraft.title)}" placeholder="Widget title (optional)" style="width:155px;padding:4px 7px;font-size:12px;" />
            <select id="dwTable" class="pixel-input" style="padding:4px 6px;font-size:12px;">
              ${tableNames.map((t) => `<option value="${esc(t)}"${t === dashDraft.table ? " selected" : ""}>Table: ${esc(t)}</option>`).join("")}
            </select>
            ${dashDraft.type !== "kpi" ? `<select id="dwGroup" class="pixel-input" style="padding:4px 6px;font-size:12px;" title="Group By Column">
              ${dCols.map((c) => `<option value="${esc(c)}"${c === dashDraft.groupCol ? " selected" : ""}>Group: ${esc(c)}</option>`).join("")}
            </select>` : ""}
            <select id="dwAgg" class="pixel-input" style="padding:4px 6px;font-size:12px;" title="Aggregation">
              ${["COUNT", "SUM", "AVG", "MIN", "MAX"].map((a) => `<option value="${a}"${a === dashDraft.agg ? " selected" : ""}>${a}</option>`).join("")}
            </select>
            ${dashDraft.agg !== "COUNT" ? `<select id="dwVal" class="pixel-input" style="padding:4px 6px;font-size:12px;" title="Value Column">
              ${dCols.map((c) => `<option value="${esc(c)}"${c === dashDraft.valueCol ? " selected" : ""}>Col: ${esc(c)}</option>`).join("")}
            </select>` : ""}
            <input id="dwColor" type="color" value="${esc(dashDraft.color)}" title="Accent Color" style="width:28px;height:28px;border:2px solid #1b2a4a;border-radius:6px;cursor:pointer;" />
            <button type="button" class="btn btn-primary btn-sm" id="btnAddDashWidget">+ Add Widget</button>
          </div>
        </div>

        ${widgets.length === 0
          ? `<div class="pixel-panel-soft" style="padding:18px;text-align:center;font-family:var(--font-mono);font-size:12.5px;color:var(--ink-muted);">No widgets yet — use the builder bar above to add KPI cards, charts, or summary tables!</div>`
          : `<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:12px;">
              ${widgets.map((w, idx) => `
                <div class="pixel-panel-soft" style="padding:10px 12px;border-top:4px solid ${esc(w.color || "#0f766e")};display:flex;flex-direction:column;gap:8px;min-width:0;">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
                    <strong style="font-family:var(--font-mono);font-size:12.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${esc(w.title)}</strong>
                    <div class="no-print" style="display:flex;gap:3px;flex-shrink:0;">
                      <button type="button" class="btn btn-sm" data-dw-left="${idx}" ${idx === 0 ? "disabled" : ""} style="padding:2px 5px;font-size:11px;" title="Move Left">◀</button>
                      <button type="button" class="btn btn-sm" data-dw-right="${idx}" ${idx === widgets.length - 1 ? "disabled" : ""} style="padding:2px 5px;font-size:11px;" title="Move Right">▶</button>
                      <button type="button" class="btn btn-danger btn-sm" data-dw-del="${idx}" style="padding:2px 6px;font-size:11px;" title="Remove Widget">✕</button>
                    </div>
                  </div>
                  ${renderDashboardWidgetBody(w)}
                </div>
              `).join("")}
            </div>`
        }
      </div>
    `;
  }

  return `<div class="base-shell-grid">${leftBaseRail}<div class="base-content-wrap">${bodyHtml}</div></div>`;
}

function ensureDashboards() {
  if (!Array.isArray(state.dbDashboard)) {
    state.dbDashboard = [
      { id: "w_kpi_stars", type: "kpi", title: "Total Quest Stars", table: "quests", agg: "SUM", groupCol: "", valueCol: "stars", color: "#d97706" },
      { id: "w_kpi_heroes", type: "kpi", title: "Active Heroes", table: "heroes", agg: "COUNT", groupCol: "", valueCol: "id", color: "#2563eb" },
      { id: "w_bar_worlds", type: "bar", title: "Stars by World", table: "quests", agg: "SUM", groupCol: "world", valueCol: "stars", color: "#0f766e" },
      { id: "w_pie_spec", type: "pie", title: "Heroes by Specialty", table: "heroes", agg: "COUNT", groupCol: "specialty", valueCol: "id", color: "#7c3aed" }
    ];
  }
  return state.dbDashboard;
}

function renderDashboardWidgetBody(w) {
  const tbl = state.db.tables[w.table];
  if (!tbl) return `<div style="font-size:12px;color:#b91c1c;">Table "${esc(w.table)}" was removed.</div>`;
  const metric = computeDashboardMetric(tbl, { agg: w.agg, groupCol: w.type === "kpi" ? "" : w.groupCol, valueCol: w.valueCol });
  const accent = w.color || "#0f766e";

  if (w.type === "kpi") {
    return `
      <div style="text-align:center;padding:12px 4px;">
        <div style="font-family:var(--font-mono);font-size:34px;font-weight:900;color:${esc(accent)};line-height:1.1;">${esc(metric.scalar)}</div>
        <div style="font-family:var(--font-mono);font-size:11px;color:var(--ink-muted);margin-top:4px;">${esc(w.agg)}(${esc(w.agg === "COUNT" ? "*" : w.valueCol)}) · ${esc(w.table)} (${tbl.rows.length} rows)</div>
      </div>
    `;
  }

  const groups = metric.groups.slice(0, 8);
  if (groups.length === 0) {
    return `<div style="font-size:12px;color:var(--ink-muted);padding:10px 0;">No rows available in "${esc(w.table)}".</div>`;
  }

  if (w.type === "table") {
    const sorted = [...groups].sort((a, b) => b.value - a.value);
    return `
      <div class="sheet-wrap">
        <table class="sheet-table" style="font-size:12px;">
          <thead><tr><th>${esc(w.groupCol)}</th><th>${esc(w.agg)}</th><th>Rows</th></tr></thead>
          <tbody>
            ${sorted.map((g) => `<tr><td style="padding:4px 6px;">${esc(g.label)}</td><td style="padding:4px 6px;font-weight:800;">${esc(g.value)}</td><td style="padding:4px 6px;">${g.count}</td></tr>`).join("")}
          </tbody>
        </table>
      </div>
    `;
  }

  const maxV = Math.max(1, ...groups.map((g) => Math.abs(g.value)));

  if (w.type === "bar") {
    const bw = Math.floor(260 / Math.max(groups.length, 1));
    const bars = groups.map((g, i) => {
      const h = Math.max(6, Math.round((Math.max(0, g.value) / maxV) * 95));
      const x = 18 + i * bw;
      const lbl = g.label.length > 9 ? `${g.label.slice(0, 8)}…` : g.label;
      return `
        <rect x="${x}" y="${115 - h}" width="${Math.max(14, bw - 10)}" height="${h}" rx="3" fill="${esc(accent)}" />
        <text x="${x + Math.max(14, bw - 10) / 2}" y="${110 - h}" text-anchor="middle" font-size="10" font-weight="bold" fill="#1b2a4a">${esc(g.value)}</text>
        <text x="${x + Math.max(14, bw - 10) / 2}" y="132" text-anchor="middle" font-size="9.5" fill="#475569">${esc(lbl)}</text>
      `;
    }).join("");
    return `<svg viewBox="0 0 300 142" style="width:100%;height:auto;max-height:165px;">${bars}<line x1="12" y1="116" x2="290" y2="116" stroke="#94a3b8" stroke-width="1.5" /></svg>`;
  }

  if (w.type === "line") {
    const step = groups.length > 1 ? 250 / (groups.length - 1) : 0;
    const pts = groups.map((g, i) => {
      const x = 25 + i * step;
      const y = 110 - Math.round((Math.max(0, g.value) / maxV) * 88);
      return { x, y, g };
    });
    const poly = pts.map((p) => `${p.x},${p.y}`).join(" ");
    const dots = pts.map((p) => {
      const lbl = p.g.label.length > 8 ? `${p.g.label.slice(0, 7)}…` : p.g.label;
      return `
        <circle cx="${p.x}" cy="${p.y}" r="4.5" fill="${esc(accent)}" stroke="#fff" stroke-width="1.5" />
        <text x="${p.x}" y="${p.y - 8}" text-anchor="middle" font-size="10" font-weight="bold" fill="#1b2a4a">${esc(p.g.value)}</text>
        <text x="${p.x}" y="132" text-anchor="middle" font-size="9.5" fill="#475569">${esc(lbl)}</text>
      `;
    }).join("");
    return `<svg viewBox="0 0 300 142" style="width:100%;height:auto;max-height:165px;"><polyline fill="none" stroke="${esc(accent)}" stroke-width="3" points="${poly}" />${dots}<line x1="14" y1="116" x2="288" y2="116" stroke="#94a3b8" stroke-width="1.5" /></svg>`;
  }

  // Pie Chart
  const palette = ["#0f766e", "#2563eb", "#d97706", "#7c3aed", "#dc2626", "#059669", "#db2777", "#475569"];
  const total = groups.reduce((s, g) => s + Math.max(0, g.value), 0) || 1;
  let angle = -Math.PI / 2;
  const slices = groups.map((g, i) => {
    const frac = Math.max(0, g.value) / total;
    const sweep = frac * Math.PI * 2;
    const x1 = 65 + 52 * Math.cos(angle);
    const y1 = 65 + 52 * Math.sin(angle);
    angle += sweep;
    const x2 = 65 + 52 * Math.cos(angle);
    const y2 = 65 + 52 * Math.sin(angle);
    const large = sweep > Math.PI ? 1 : 0;
    const col = palette[i % palette.length];
    return frac >= 0.999
      ? `<circle cx="65" cy="65" r="52" fill="${col}" />`
      : `<path d="M65,65 L${x1.toFixed(1)},${y1.toFixed(1)} A52,52 0 ${large},1 ${x2.toFixed(1)},${y2.toFixed(1)} Z" fill="${col}" stroke="#fff" stroke-width="1.5" />`;
  }).join("");
  const legend = groups.map((g, i) => `
    <div style="display:flex;align-items:center;gap:5px;font-family:var(--font-mono);font-size:11px;">
      <span style="width:10px;height:10px;border-radius:2px;background:${palette[i % palette.length]};flex-shrink:0;"></span>
      <span style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${esc(g.label)}: <strong>${esc(g.value)}</strong></span>
    </div>
  `).join("");
  return `
    <div style="display:flex;align-items:center;gap:12px;flex-wrap:wrap;">
      <svg viewBox="0 0 130 130" style="width:118px;height:118px;flex-shrink:0;">${slices}</svg>
      <div style="display:flex;flex-direction:column;gap:4px;min-width:100px;flex:1;">${legend}</div>
    </div>
  `;
}

function openImportWizardModal() {
  let step = 1; // 1 = source picker, 2 = schema & preview, 3 = sql confirm
  let sourceKind = ""; // csv | xlsx | json | sql
  let tableName = "imported_data";
  let importMode = "create"; // create | append
  let appendTarget = activeTableName;
  let hasHeader = true;
  let rawMatrix = [];
  let xlsxSheets = [];
  let xlsxSheetIdx = 0;
  let draft = { columns: [], rawRows: [] };
  let sqlParsedDb = null;
  let sqlMode = "merge"; // merge | replace
  let pasteText = "";
  let errorMsg = "";

  const SAMPLE_CSV = `id,student,subject,score,grade\n1,Erica,Math,96,A\n2,William,Science,88,B\n3,June,History,94,A\n4,Rosie,Math,91,A\n5,Shelby,Science,85,B`;

  function rebuildFromMatrix() {
    draft = buildDraftFromMatrix(rawMatrix, hasHeader);
  }

  function draw() {
    const existingTables = Object.keys(state.db.tables);
    if (!existingTables.includes(appendTarget)) appendTarget = existingTables[0] || "";

    let inner = "";
    if (step === 1) {
      inner = `
        <p style="font-size:12.5px;color:var(--ink-muted);margin:0 0 10px;">Import datasets from <strong>CSV / TSV</strong>, <strong>Spreadsheet (.xlsx)</strong>, <strong>JSON</strong>, or <strong>SQL (.sql)</strong> files — or paste tabular data below.</p>
        ${errorMsg ? `<div style="background:#fee2e2;color:#991b1b;padding:7px 10px;border-radius:8px;font-family:var(--font-mono);font-size:12px;margin-bottom:8px;">⚠️ ${esc(errorMsg)}</div>` : ""}
        <div class="pixel-panel-soft" style="padding:12px;margin-bottom:10px;text-align:center;">
          <label class="btn btn-primary" style="cursor:pointer;">
            📂 Choose File (.csv, .tsv, .xlsx, .json, .sql)
            <input type="file" id="wizFileInp" accept=".csv,.tsv,.xlsx,.json,.sql,.txt" hidden />
          </label>
        </div>
        <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin-bottom:4px;display:flex;justify-content:space-between;align-items:center;">
          <span>Or Paste CSV / TSV / JSON Data:</span>
          <button type="button" class="btn btn-sm" id="wizLoadSample">✨ Load Sample CSV</button>
        </div>
        <textarea id="wizPaste" class="pixel-input" rows="5" placeholder="name,score,level&#10;Erica,95,8&#10;William,88,6" style="width:100%;font-family:var(--font-mono);font-size:12px;box-sizing:border-box;margin-bottom:10px;">${esc(pasteText)}</textarea>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn btn-sm" id="wizCancel">Cancel</button>
          <button type="button" class="btn btn-gold btn-sm" id="wizParsePaste">Next: Configure Schema ▶</button>
        </div>
      `;
    } else if (step === 3 && sqlParsedDb) {
      const parsedNames = Object.keys(sqlParsedDb.tables);
      inner = `
        <p style="font-size:13px;margin:0 0 10px;">Parsed SQL script containing <strong>${parsedNames.length} table(s)</strong>:</p>
        <ul style="font-family:var(--font-mono);font-size:12.5px;margin:0 0 12px;padding-left:20px;">
          ${parsedNames.map((n) => `<li><strong>${esc(n)}</strong> — ${sqlParsedDb.tables[n].columns.length} columns, ${sqlParsedDb.tables[n].rows.length} rows</li>`).join("")}
        </ul>
        <div style="display:flex;gap:12px;margin-bottom:12px;font-family:var(--font-mono);font-size:12.5px;">
          <label><input type="radio" name="wizSqlMode" value="merge"${sqlMode === "merge" ? " checked" : ""} /> Merge tables into current DB</label>
          <label><input type="radio" name="wizSqlMode" value="replace"${sqlMode === "replace" ? " checked" : ""} /> Replace entire DB</label>
        </div>
        <div style="display:flex;justify-content:space-between;gap:8px;">
          <button type="button" class="btn btn-sm" id="wizBack">◀ Back</button>
          <button type="button" class="btn btn-primary btn-sm" id="wizConfirmSql">✅ Import SQL Tables</button>
        </div>
      `;
    } else {
      const previewRows = draft.rawRows.slice(0, 5);
      inner = `
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:8px;">
          ${xlsxSheets.length > 1 ? `
            <label style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Worksheet:
              <select id="wizXlsxSheet" class="pixel-input" style="padding:4px 6px;font-size:12px;">
                ${xlsxSheets.map((s, i) => `<option value="${i}"${i === xlsxSheetIdx ? " selected" : ""}>${esc(s.name)} (${s.matrix.length} rows)</option>`).join("")}
              </select>
            </label>
          ` : ""}
          <label style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Mode:
            <select id="wizMode" class="pixel-input" style="padding:4px 6px;font-size:12px;">
              <option value="create"${importMode === "create" ? " selected" : ""}>Create New Table</option>
              <option value="append"${importMode === "append" ? " selected" : ""}>Append to Existing</option>
            </select>
          </label>
          ${importMode === "create"
            ? `<label style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Table Name: <input id="wizTblName" class="pixel-input" value="${esc(tableName)}" style="width:140px;padding:4px 6px;font-size:12px;" /></label>`
            : `<label style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Target: <select id="wizAppendTbl" class="pixel-input" style="padding:4px 6px;font-size:12px;">${existingTables.map((t) => `<option value="${esc(t)}"${t === appendTarget ? " selected" : ""}>${esc(t)}</option>`).join("")}</select></label>`
          }
          ${sourceKind !== "json" ? `<label style="font-family:var(--font-mono);font-size:12px;font-weight:800;"><input type="checkbox" id="wizHasHeader"${hasHeader ? " checked" : ""} /> First row is header</label>` : ""}
        </div>

        <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin-bottom:4px;">Column Schema (${draft.columns.length} detected):</div>
        <div class="sheet-wrap" style="max-height:175px;overflow-y:auto;margin-bottom:10px;">
          <table class="sheet-table" style="font-size:12px;">
            <thead><tr><th>Use</th><th>Column Name</th><th>Type</th><th>🔑 PK</th></tr></thead>
            <tbody>
              ${draft.columns.map((c, i) => `
                <tr>
                  <td style="text-align:center;"><input type="checkbox" data-wc-inc="${i}"${c.include ? " checked" : ""} /></td>
                  <td style="padding:3px;"><input class="pixel-input" data-wc-name="${i}" value="${esc(c.name)}" style="width:120px;padding:2px 5px;font-size:12px;" /></td>
                  <td style="padding:3px;"><select class="pixel-input" data-wc-type="${i}" style="padding:2px 5px;font-size:12px;">${["INTEGER", "TEXT", "REAL", "DATE", "BOOLEAN"].map((tp) => `<option value="${tp}"${c.type === tp ? " selected" : ""}>${tp}</option>`).join("")}</select></td>
                  <td style="text-align:center;"><input type="checkbox" data-wc-pk="${i}"${c.pk ? " checked" : ""} /></td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>

        <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin-bottom:4px;">Data Preview (showing ${previewRows.length} of ${draft.rawRows.length} rows):</div>
        <div class="sheet-wrap" style="max-height:150px;overflow-y:auto;margin-bottom:10px;">
          <table class="sheet-table" style="font-size:11.5px;">
            <thead><tr>${draft.columns.filter((c) => c.include).map((c) => `<th>${esc(c.name)}</th>`).join("")}</tr></thead>
            <tbody>
              ${previewRows.map((r) => `<tr>${draft.columns.map((c, idx) => c.include ? `<td style="padding:3px 6px;">${esc(r[idx] ?? "")}</td>` : "").join("")}</tr>`).join("")}
            </tbody>
          </table>
        </div>

        <div style="display:flex;justify-content:space-between;gap:8px;">
          <button type="button" class="btn btn-sm" id="wizBack">◀ Back</button>
          <button type="button" class="btn btn-primary btn-sm" id="wizConfirm">✅ Import ${draft.rawRows.length} Row(s)</button>
        </div>
      `;
    }

    modalRoot.innerHTML = `
      <div class="modal-backdrop" id="wizBackdrop">
        <div class="modal-card" style="max-width:640px;text-align:left;">
          <div class="section-head" style="margin-bottom:8px;">
            <h2 style="margin:0;">📥 Dataset Import Wizard ${step === 1 ? "(Step 1/2: Source)" : "(Step 2/2: Configure)"}</h2>
            <button type="button" class="btn btn-sm" id="wizCloseX">✕</button>
          </div>
          ${inner}
        </div>
      </div>
    `;

    const close = () => { modalRoot.innerHTML = ""; };
    modalRoot.querySelector("#wizCloseX")?.addEventListener("click", close);
    modalRoot.querySelector("#wizCancel")?.addEventListener("click", close);
    modalRoot.querySelector("#wizBackdrop")?.addEventListener("click", (e) => { if (e.target.id === "wizBackdrop") close(); });
    modalRoot.querySelector("#wizBack")?.addEventListener("click", () => { step = 1; errorMsg = ""; draw(); });

    modalRoot.querySelector("#wizLoadSample")?.addEventListener("click", () => { pasteText = SAMPLE_CSV; tableName = "student_scores"; draw(); });
    modalRoot.querySelector("#wizPaste")?.addEventListener("input", (e) => { pasteText = e.target.value; });
    modalRoot.querySelector("#wizParsePaste")?.addEventListener("click", () => {
      errorMsg = "";
      const txt = pasteText.trim();
      if (!txt) { errorMsg = "Please choose a file or paste CSV / TSV / JSON data first."; draw(); return; }
      try {
        if (txt.startsWith("[") || txt.startsWith("{")) {
          sourceKind = "json";
          draft = buildDraftFromJson(txt);
        } else {
          sourceKind = "csv";
          rawMatrix = parseDelimitedText(txt);
          if (rawMatrix.length === 0) throw new Error("No rows detected in pasted text.");
          rebuildFromMatrix();
        }
        step = 2; draw();
      } catch (err) { errorMsg = err.message; draw(); }
    });

    modalRoot.querySelector("#wizFileInp")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      errorMsg = "";
      const ext = file.name.split(".").pop().toLowerCase();
      tableName = sanitizeIdentifier(file.name.replace(/\.[^.]+$/, ""), "imported_data");
      try {
        if (ext === "sql") {
          sqlParsedDb = importSqlScript(await file.text());
          if (Object.keys(sqlParsedDb.tables).length === 0) throw new Error("No tables found in SQL file.");
          sourceKind = "sql"; step = 3; draw(); return;
        }
        if (ext === "xlsx") {
          xlsxSheets = await parseXlsxToMatrices(await file.arrayBuffer());
          xlsxSheetIdx = 0;
          if (xlsxSheets.length === 0 || xlsxSheets[0].matrix.length === 0) throw new Error("Workbook appears empty.");
          sourceKind = "xlsx";
          rawMatrix = xlsxSheets[0].matrix;
          tableName = sanitizeIdentifier(xlsxSheets[0].name, tableName);
          rebuildFromMatrix();
          step = 2; draw(); return;
        }
        if (ext === "json") {
          sourceKind = "json";
          draft = buildDraftFromJson(await file.text());
          step = 2; draw(); return;
        }
        sourceKind = "csv";
        rawMatrix = parseDelimitedText(await file.text(), ext === "tsv" ? "\t" : null);
        if (rawMatrix.length === 0) throw new Error("No rows found in file.");
        rebuildFromMatrix();
        step = 2; draw();
      } catch (err) { errorMsg = err.message; draw(); }
    });

    modalRoot.querySelector("#wizXlsxSheet")?.addEventListener("change", (e) => {
      xlsxSheetIdx = Number(e.target.value);
      rawMatrix = xlsxSheets[xlsxSheetIdx].matrix;
      tableName = sanitizeIdentifier(xlsxSheets[xlsxSheetIdx].name, "sheet_data");
      rebuildFromMatrix();
      draw();
    });
    modalRoot.querySelector("#wizMode")?.addEventListener("change", (e) => { importMode = e.target.value; draw(); });
    modalRoot.querySelector("#wizTblName")?.addEventListener("input", (e) => { tableName = e.target.value; });
    modalRoot.querySelector("#wizAppendTbl")?.addEventListener("change", (e) => { appendTarget = e.target.value; });
    modalRoot.querySelector("#wizHasHeader")?.addEventListener("change", (e) => { hasHeader = e.target.checked; rebuildFromMatrix(); draw(); });

    modalRoot.querySelectorAll("[data-wc-inc]").forEach((ch) => ch.addEventListener("change", () => { draft.columns[Number(ch.dataset.wcInc)].include = ch.checked; draw(); }));
    modalRoot.querySelectorAll("[data-wc-name]").forEach((inp) => inp.addEventListener("input", () => { draft.columns[Number(inp.dataset.wcName)].name = inp.value; }));
    modalRoot.querySelectorAll("[data-wc-type]").forEach((sel) => sel.addEventListener("change", () => { draft.columns[Number(sel.dataset.wcType)].type = sel.value; }));
    modalRoot.querySelectorAll("[data-wc-pk]").forEach((ch) => ch.addEventListener("change", () => { draft.columns[Number(ch.dataset.wcPk)].pk = ch.checked; }));

    modalRoot.querySelectorAll('input[name="wizSqlMode"]').forEach((r) => r.addEventListener("change", () => { sqlMode = r.value; }));
    modalRoot.querySelector("#wizConfirmSql")?.addEventListener("click", () => {
      if (sqlMode === "replace") {
        state.db = sqlParsedDb;
      } else {
        Object.assign(state.db.tables, sqlParsedDb.tables);
      }
      activeTableName = Object.keys(sqlParsedDb.tables)[0] || Object.keys(state.db.tables)[0];
      baseSubView = "tables";
      close(); persist(true);
      showToast(`📥 Imported ${Object.keys(sqlParsedDb.tables).length} SQL table(s)!`);
    });

    modalRoot.querySelector("#wizConfirm")?.addEventListener("click", () => {
      const mat = materializeImportedTable(draft.columns, draft.rawRows);
      if (mat.columns.length === 0) { showToast("⚠️ Select at least one column!"); return; }
      if (importMode === "append" && state.db.tables[appendTarget]) {
        const target = state.db.tables[appendTarget];
        target.rows.push(...mat.rows);
        activeTableName = appendTarget;
        showToast(`📥 Appended ${mat.rows.length} rows into "${appendTarget}"!`);
      } else {
        const cleanName = sanitizeIdentifier(tableName, "imported_data");
        state.db.tables[cleanName] = mat;
        activeTableName = cleanName;
        showToast(`📥 Imported "${cleanName}" (${mat.rows.length} rows)!`);
      }
      state.flags.addedDbRow = true;
      baseSubView = "tables";
      close(); persist(true);
    });
  }
  draw();
}

function openExportDatasetModal() {
  let scope = "all"; // all | active
  const baseSlug = (state.dbTitle || "database").replace(/[^a-z0-9_-]/gi, "_");

  function draw() {
    const tblCount = Object.keys(state.db.tables).length;
    modalRoot.innerHTML = `
      <div class="modal-backdrop" id="expBackdrop">
        <div class="modal-card" style="max-width:480px;text-align:left;">
          <div class="section-head" style="margin-bottom:8px;">
            <h2 style="margin:0;">📤 Export Dataset</h2>
            <button type="button" class="btn btn-sm" id="expCloseX">✕</button>
          </div>
          <div style="display:flex;gap:12px;margin-bottom:12px;font-family:var(--font-mono);font-size:12.5px;">
            <label><input type="radio" name="expScope" value="all"${scope === "all" ? " checked" : ""} /> Entire Database (${tblCount} tables)</label>
            <label><input type="radio" name="expScope" value="active"${scope === "active" ? " checked" : ""} /> Active Table (${esc(activeTableName)})</label>
          </div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
            <button type="button" class="btn btn-primary" id="btnExpXlsx" style="justify-content:center;">📊 Spreadsheet (.xlsx)</button>
            <button type="button" class="btn btn-gold" id="btnExpCsv" style="justify-content:center;">📄 CSV (.csv)</button>
            <button type="button" class="btn" id="btnExpJson" style="justify-content:center;">📦 JSON (.json)</button>
            <button type="button" class="btn" id="btnExpSql" style="justify-content:center;">🗄️ SQL Script (.sql)</button>
          </div>
          <p style="font-size:11.5px;color:var(--ink-muted);margin:10px 0 0;">Tip: Exporting the Entire Database as <strong>.xlsx</strong> creates a multi-sheet workbook with one worksheet per table!</p>
        </div>
      </div>
    `;
    const close = () => { modalRoot.innerHTML = ""; };
    modalRoot.querySelector("#expCloseX")?.addEventListener("click", close);
    modalRoot.querySelector("#expBackdrop")?.addEventListener("click", (e) => { if (e.target.id === "expBackdrop") close(); });
    modalRoot.querySelectorAll('input[name="expScope"]').forEach((r) => r.addEventListener("change", () => { scope = r.value; draw(); }));

    modalRoot.querySelector("#btnExpXlsx")?.addEventListener("click", () => {
      const only = scope === "active" ? activeTableName : null;
      const bytes = exportDatabaseToXlsx(state.db, only);
      downloadBlob(bytes, `${only || baseSlug}.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      state.flags.exportedSql = true; close(); persist(true);
      showToast(`📊 Exported ${only || baseSlug}.xlsx!`);
    });
    modalRoot.querySelector("#btnExpCsv")?.addEventListener("click", () => {
      const tbl = state.db.tables[activeTableName];
      downloadBlob(new TextEncoder().encode(exportTableCsv(tbl)), `${activeTableName}.csv`, "text/csv");
      state.flags.exportedSql = true; close(); persist(true);
      showToast(`📄 Exported ${activeTableName}.csv!`);
    });
    modalRoot.querySelector("#btnExpJson")?.addEventListener("click", () => {
      const payload = scope === "active"
        ? state.db.tables[activeTableName].rows
        : Object.fromEntries(Object.entries(state.db.tables).map(([k, t]) => [k, t.rows]));
      downloadBlob(new TextEncoder().encode(JSON.stringify(payload, null, 2)), `${scope === "active" ? activeTableName : baseSlug}.json`, "application/json");
      state.flags.exportedSql = true; close(); persist(true);
      showToast(`📦 Exported ${scope === "active" ? activeTableName : baseSlug}.json!`);
    });
    modalRoot.querySelector("#btnExpSql")?.addEventListener("click", () => {
      const subsetDb = scope === "active" ? { tables: { [activeTableName]: state.db.tables[activeTableName] } } : state.db;
      downloadBlob(new TextEncoder().encode(exportSqlScript(subsetDb)), `${scope === "active" ? activeTableName : baseSlug}.sql`, "application/sql");
      state.flags.exportedSql = true; close(); persist(true);
      showToast(`🗄️ Exported ${scope === "active" ? activeTableName : baseSlug}.sql!`);
    });
  }
  draw();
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

function getActiveDocTitle() {
  if (state.activeApp === "writer") return state.writerTitle || "My_First_Report";
  if (state.activeApp === "sheets") return state.sheetTitle || "Family_Budget";
  if (state.activeApp === "slides") return state.slidesTitle || "My_Awesome_Deck";
  return state.dbTitle || "Family_Quest_DB";
}

function setActiveDocTitle(val) {
  if (state.activeApp === "writer") state.writerTitle = val;
  else if (state.activeApp === "sheets") state.sheetTitle = val;
  else if (state.activeApp === "slides") state.slidesTitle = val;
  else state.dbTitle = val;
}

function getRibbonTabsForApp() {
  if (state.activeApp === "writer") {
    const tabs = [
      { id: "home", label: "Home" },
      { id: "insert", label: "Insert" },
      { id: "layout", label: "Layout" },
      { id: "file", label: "File" }
    ];
    tabs.push({ id: "table", label: "🛠️ Table Tools", context: true, hidden: !writerInTable });
    return tabs;
  }
  if (state.activeApp === "sheets") {
    return [
      { id: "home", label: "Home" },
      { id: "data", label: "Data & Charts" },
      { id: "file", label: "File" }
    ];
  }
  if (state.activeApp === "slides") {
    const slide = state.slides[Math.min(activeSlideIdx, state.slides.length - 1)];
    const hasSel = Boolean((slide?.items || []).find((x) => x.id === selectedSlideItemId));
    return [
      { id: "home", label: "Home" },
      { id: "insert", label: "Insert" },
      { id: "design", label: "Design" },
      { id: "file", label: "File" },
      { id: "item", label: "🎨 Item Tools", context: true, hidden: !hasSel }
    ];
  }
  return [
    { id: "views", label: "Views" },
    { id: "data", label: "Import / Export" }
  ];
}

function getValidRibbonTab() {
  const tabs = getRibbonTabsForApp().filter((t) => !t.hidden);
  if (tabs.some((t) => t.id === ribbonTab)) return ribbonTab;
  ribbonTab = tabs[0].id;
  return ribbonTab;
}

function renderRibbonTabs() {
  const active = getValidRibbonTab();
  return getRibbonTabsForApp()
    .map((t) => `<button type="button" class="rbn-tab${t.id === active ? " is-active" : ""}${t.context ? " is-context" : ""}" data-ribbon-tab="${t.id}"${t.id === "table" ? ` id="ctxTableTab"` : ""}${t.hidden ? ` style="display:none;"` : ""}>${t.label}</button>`)
    .join("");
}

function renderDockedRibbon() {
  const tab = getValidRibbonTab();

  if (state.activeApp === "writer") {
    if (tab === "insert") {
      return `
        <button type="button" class="rbn-btn is-primary" id="btnInsertTable" title="Insert Custom Table">${ico("table")}<span>+ Table</span></button>
        <button type="button" class="rbn-btn" id="btnInsertCallout" title="Insert Callout Box">${ico("callout")}<span>Callout</span></button>
        <button type="button" class="rbn-btn" id="btnInsertSticker" title="Insert Hero Sticker">⭐<span>Sticker</span></button>
      `;
    }
    if (tab === "layout") {
      return `
        <span style="font-family:var(--font-mono);font-size:11.5px;font-weight:900;color:var(--ink-muted);">Margins:</span>
        <select id="selWriterMargin" class="rbn-input" title="Page Margins">
          <option value="narrow"${state.writerMargin === "narrow" ? " selected" : ""}>Narrow (0.5")</option>
          <option value="normal"${state.writerMargin === "normal" ? " selected" : ""}>Normal (1.0")</option>
          <option value="wide"${state.writerMargin === "wide" ? " selected" : ""}>Wide (1.5")</option>
        </select>
        <span class="office-divider"></span>
        <button type="button" class="rbn-btn is-gold" id="btnPrintDoc" title="Print Document (Ctrl+P)">${ico("print")}<span>Print Preview</span></button>
      `;
    }
    if (tab === "file") {
      return `
        <input id="writerFileName" class="rbn-input" type="text" value="${esc(state.writerTitle)}" style="width:140px;" title="Document Name" />
        <button type="button" class="rbn-btn is-primary" id="btnExportDocx" title="Save .docx (Ctrl+S)">${ico("save")}<span>Save .docx</span></button>
        <label class="rbn-btn" title="Open .docx">${ico("open")}<span>Open .docx</span><input type="file" id="inpOpenDocx" accept=".docx" hidden /></label>
        <button type="button" class="rbn-btn is-gold" id="btnPrintDoc" title="Print Document (Ctrl+P)">${ico("print")}<span>Print</span></button>
      `;
    }
    if (tab === "table") {
      return `
        <button type="button" class="rbn-btn" data-tbl-act="addRowAbove" title="Insert Row Above">⬆ +Row</button>
        <button type="button" class="rbn-btn" data-tbl-act="addRowBelow" title="Insert Row Below">⬇ +Row</button>
        <button type="button" class="rbn-btn" data-tbl-act="delRow" title="Delete Current Row">− Row</button>
        <span class="office-divider"></span>
        <button type="button" class="rbn-btn" data-tbl-act="addColLeft" title="Insert Column Left">⬅ +Col</button>
        <button type="button" class="rbn-btn" data-tbl-act="addColRight" title="Insert Column Right">➡ +Col</button>
        <button type="button" class="rbn-btn" data-tbl-act="delCol" title="Delete Current Column">− Col</button>
        <span class="office-divider"></span>
        <button type="button" class="rbn-btn is-gold" data-tbl-act="toggleHeader" title="Toggle Header Row Shading">★ Header</button>
        <button type="button" class="rbn-btn is-danger" data-tbl-act="delTable" title="Delete Entire Table">🗑 Table</button>
      `;
    }
    // Home tab
    return `
      <button type="button" class="rbn-btn" data-cmd="undo" title="Undo (Ctrl+Z)">↩</button>
      <button type="button" class="rbn-btn" data-cmd="redo" title="Redo (Ctrl+Y)">↪</button>
      <span class="office-divider"></span>
      <select id="selWriterFont" class="rbn-input" title="Font Family">
        <option value="sans"${state.writerFont === "sans" ? " selected" : ""}>Sans</option>
        <option value="serif"${state.writerFont === "serif" ? " selected" : ""}>Serif</option>
        <option value="mono"${state.writerFont === "mono" ? " selected" : ""}>Mono</option>
      </select>
      <select id="selWriterSize" class="rbn-input" title="Font Size">
        ${["14px", "16px", "18px", "22px"].map((sz) => `<option value="${sz}"${state.writerSize === sz ? " selected" : ""}>${sz}</option>`).join("")}
      </select>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" data-cmd="formatBlock" data-val="H1" title="Heading 1">H1</button>
      <button type="button" class="rbn-btn" data-cmd="formatBlock" data-val="H2" title="Heading 2">H2</button>
      <button type="button" class="rbn-btn" data-cmd="formatBlock" data-val="P" title="Normal Paragraph">P</button>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" data-cmd="bold" title="Bold (Ctrl+B)"><strong>B</strong></button>
      <button type="button" class="rbn-btn" data-cmd="italic" title="Italic (Ctrl+I)"><em>I</em></button>
      <button type="button" class="rbn-btn" data-cmd="underline" title="Underline (Ctrl+U)"><u>U</u></button>
      <input type="color" id="writerColor" value="#1b2a4a" title="Text Color" style="width:26px;height:26px;border:2px solid #1b2a4a;border-radius:6px;cursor:pointer;flex-shrink:0;" />
      <input type="color" id="writerHiColor" value="#fef08a" title="Highlight Color" style="width:26px;height:26px;border:2px solid #1b2a4a;border-radius:6px;cursor:pointer;flex-shrink:0;" />
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" data-cmd="justifyLeft" title="Align Left">⬅</button>
      <button type="button" class="rbn-btn" data-cmd="justifyCenter" title="Center">↔</button>
      <button type="button" class="rbn-btn" data-cmd="justifyRight" title="Align Right">➡</button>
      <button type="button" class="rbn-btn" data-cmd="insertUnorderedList" title="Bullet List">•</button>
      <button type="button" class="rbn-btn" data-cmd="insertOrderedList" title="Numbered List">1.</button>
    `;
  }

  if (state.activeApp === "sheets") {
    const sheet = getCurSheet();
    const curFmt = sheet.formats?.[activeCell] || {};
    if (tab === "data") {
      return `
        <button type="button" class="rbn-btn" id="btnSortAZ" title="Sort A→Z">↕<span>Sort A→Z</span></button>
        <button type="button" class="rbn-btn${showPivot ? " is-primary" : ""}" id="btnTogglePivot" title="Toggle Pivot Table">${ico("pivot")}<span>Pivot Table</span></button>
        <span class="office-divider"></span>
        <span style="font-family:var(--font-mono);font-size:11.5px;font-weight:900;color:var(--ink-muted);">Chart:</span>
        <button type="button" class="rbn-btn${state.chartType === "bar" ? " is-active" : ""}" data-chart-type="bar">📊 Bar</button>
        <button type="button" class="rbn-btn${state.chartType === "line" ? " is-active" : ""}" data-chart-type="line">📈 Line</button>
        <button type="button" class="rbn-btn${state.chartType === "pie" ? " is-active" : ""}" data-chart-type="pie">🥧 Pie</button>
      `;
    }
    if (tab === "file") {
      return `
        <input id="sheetFileName" class="rbn-input" type="text" value="${esc(state.sheetTitle)}" style="width:140px;" title="Workbook Name" />
        <button type="button" class="rbn-btn is-primary" id="btnExportXlsx" title="Save .xlsx (Ctrl+S)">${ico("save")}<span>Save .xlsx</span></button>
        <label class="rbn-btn" title="Open .xlsx">${ico("open")}<span>Open .xlsx</span><input type="file" id="inpOpenXlsx" accept=".xlsx" hidden /></label>
        <button type="button" class="rbn-btn is-gold" id="btnPrintSheet" title="Print Sheet (Ctrl+P)">${ico("print")}<span>Print</span></button>
      `;
    }
    return `
      <button type="button" class="rbn-btn${curFmt.bold ? " is-active" : ""}" id="btnCellBold" title="Bold Cell"><strong>B</strong></button>
      <button type="button" class="rbn-btn${curFmt.currency ? " is-active" : ""}" id="btnCellCurrency" title="Currency Format ($)">$</button>
      <button type="button" class="rbn-btn${curFmt.percent ? " is-active" : ""}" id="btnCellPercent" title="Percent Format (%)">%</button>
      <button type="button" class="rbn-btn${curFmt.bg ? " is-active" : ""}" id="btnCellFill" title="Highlight Fill">🎨 Fill</button>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn" id="btnSortAZ" title="Sort A→Z">↕<span>Sort</span></button>
      <button type="button" class="rbn-btn${showPivot ? " is-primary" : ""}" id="btnTogglePivot" title="Pivot Table">${ico("pivot")}<span>Pivot</span></button>
      <button type="button" class="rbn-btn" id="btnFxList" title="Formula Reference (32+ Functions)">ƒx<span>Formulas</span></button>
    `;
  }

  if (state.activeApp === "slides") {
    const slide = state.slides[Math.min(activeSlideIdx, state.slides.length - 1)];
    const selItem = (slide?.items || []).find((x) => x.id === selectedSlideItemId);
    if (tab === "insert") {
      return `
        <button type="button" class="rbn-btn" data-stencil="title" title="Add Title">T<span>Title</span></button>
        <button type="button" class="rbn-btn" data-stencil="sticky" title="Add Sticky Note">${ico("callout")}<span>Sticky</span></button>
        <button type="button" class="rbn-btn" data-stencil="star" title="Add Star">⭐<span>Star</span></button>
        <button type="button" class="rbn-btn" data-stencil="arrow" title="Add Arrow">➔<span>Arrow</span></button>
        <button type="button" class="rbn-btn" data-stencil="hero" title="Add Hero Sprite">🦸<span>Hero</span></button>
      `;
    }
    if (tab === "design") {
      return `
        <span style="font-family:var(--font-mono);font-size:11.5px;font-weight:900;color:var(--ink-muted);">Slide Theme:</span>
        <select id="selSlideTheme" class="rbn-input" title="Slide Theme">
          ${Object.entries(SLIDE_THEMES).map(([k, v]) => `<option value="${k}"${k === state.slidesTheme ? " selected" : ""}>${v.name}</option>`).join("")}
        </select>
        <span class="office-divider"></span>
        <button type="button" class="rbn-btn is-gold" id="btnPresentMode" title="Present Fullscreen">${ico("present")}<span>Present</span></button>
      `;
    }
    if (tab === "file") {
      return `
        <input id="slidesFileName" class="rbn-input" type="text" value="${esc(state.slidesTitle)}" style="width:140px;" title="Deck Name" />
        <button type="button" class="rbn-btn is-primary" id="btnExportPptx" title="Save .pptx (Ctrl+S)">${ico("save")}<span>Save .pptx</span></button>
        <label class="rbn-btn" title="Open .pptx">${ico("open")}<span>Open .pptx</span><input type="file" id="inpOpenPptx" accept=".pptx" hidden /></label>
        <button type="button" class="rbn-btn is-gold" id="btnPrintSlides" title="Print Slides (Ctrl+P)">${ico("print")}<span>Print</span></button>
      `;
    }
    if (tab === "item" && selItem) {
      return `
        <span style="font-family:var(--font-mono);font-size:11.5px;font-weight:900;color:#92400e;">Selected Item:</span>
        <input type="color" id="inpItemBg" value="${selItem.bg && selItem.bg.startsWith("#") ? selItem.bg : "#fef3c7"}" title="Box Fill Color" style="width:26px;height:26px;border:2px solid #1b2a4a;border-radius:6px;flex-shrink:0;" />
        <button type="button" class="rbn-btn" id="btnItemWider" title="Make Wider">+W</button>
        <button type="button" class="rbn-btn" id="btnItemNarrow" title="Make Narrower">-W</button>
        <button type="button" class="rbn-btn is-danger" id="btnDelItem" title="Delete Selected Item">🗑 Delete</button>
      `;
    }
    return `
      <button type="button" class="rbn-btn is-primary" id="btnAddSlide" title="New Slide">+ Slide</button>
      <button type="button" class="rbn-btn" id="btnDupSlide" title="Duplicate Slide">❐<span>Duplicate</span></button>
      <button type="button" class="rbn-btn" id="btnMoveSlideUp" title="Move Slide Up" ${activeSlideIdx === 0 ? "disabled" : ""}>▲</button>
      <button type="button" class="rbn-btn" id="btnMoveSlideDown" title="Move Slide Down" ${activeSlideIdx >= state.slides.length - 1 ? "disabled" : ""}>▼</button>
      <button type="button" class="rbn-btn" id="btnDelSlide" title="Delete Slide" ${state.slides.length <= 1 ? "disabled" : ""}>🗑</button>
      <span class="office-divider"></span>
      <button type="button" class="rbn-btn is-gold" id="btnPresentMode" title="Present Fullscreen">${ico("present")}<span>Present</span></button>
    `;
  }

  // Base
  if (tab === "data") {
    return `
      <input id="dbFileName" class="rbn-input" type="text" value="${esc(state.dbTitle || "Family_Quest_DB")}" style="width:140px;" title="Database Name" />
      <button type="button" class="rbn-btn is-gold" id="btnOpenImportWizard" title="Import CSV, XLSX, JSON, or SQL">📥<span>Import Wizard</span></button>
      <button type="button" class="rbn-btn is-primary" id="btnOpenExportModal" title="Export XLSX, CSV, JSON, or SQL (Ctrl+S)">📤<span>Export Dataset</span></button>
      <button type="button" class="rbn-btn" id="btnPyodideSqlite" title="Pyodide SQLite3">🐍<span>${pyodideStatus === "ready" ? "SQLite✓" : pyodideStatus === "loading" ? "..." : "SQLite"}</span></button>
      <button type="button" class="rbn-btn" id="btnPrintBase" title="Print Report / Dashboard (Ctrl+P)">${ico("print")}<span>Print</span></button>
    `;
  }
  return `
    <button type="button" class="rbn-btn${baseSubView === "tables" ? " is-primary" : ""}" data-base-view="tables" title="Tables Datasheet">${ico("table")}<span>Tables</span></button>
    <button type="button" class="rbn-btn${baseSubView === "design" ? " is-primary" : ""}" data-base-view="design" title="Schema Designer">🛠️<span>Schema</span></button>
    <button type="button" class="rbn-btn${baseSubView === "sql" ? " is-primary" : ""}" data-base-view="sql" title="SQL Studio">${ico("sql")}<span>SQL</span></button>
    <button type="button" class="rbn-btn${baseSubView === "form" ? " is-primary" : ""}" data-base-view="form" title="Data Entry Form">${ico("writer")}<span>Form</span></button>
    <button type="button" class="rbn-btn${baseSubView === "report" ? " is-primary" : ""}" data-base-view="report" title="Printable Report">${ico("chart")}<span>Report</span></button>
    <button type="button" class="rbn-btn${baseSubView === "dashboard" ? " is-primary" : ""}" data-base-view="dashboard" title="Interactive Dashboards">📈<span>Dashboards</span></button>
    <span class="office-divider"></span>
    <button type="button" class="rbn-btn is-gold" id="btnOpenImportWizard" title="Import CSV, XLSX, JSON, or SQL">📥<span>Import</span></button>
    <button type="button" class="rbn-btn is-primary" id="btnOpenExportModal" title="Export Dataset">📤<span>Export</span></button>
  `;
}

function openInsertTableModal(editor, syncWriter) {
  let rows = 3, cols = 3, hasHeader = true;
  modalRoot.innerHTML = `
    <div class="modal-backdrop" id="insTblB">
      <div class="modal-card" style="max-width:340px;text-align:left;">
        <div class="section-head" style="margin-bottom:8px;">
          <h2 style="margin:0;">📊 Insert Table</h2>
          <button type="button" class="btn btn-sm" id="insTblClose">✕</button>
        </div>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-bottom:10px;">
          <label style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Rows (1–10):
            <input id="insTblRows" class="pixel-input" type="number" min="1" max="10" value="3" style="width:100%;margin-top:4px;padding:5px;" />
          </label>
          <label style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Columns (1–8):
            <input id="insTblCols" class="pixel-input" type="number" min="1" max="8" value="3" style="width:100%;margin-top:4px;padding:5px;" />
          </label>
        </div>
        <label style="font-family:var(--font-mono);font-size:12px;font-weight:800;display:block;margin-bottom:12px;">
          <input type="checkbox" id="insTblHdr" checked /> Include shaded header row
        </label>
        <div style="display:flex;justify-content:flex-end;gap:8px;">
          <button type="button" class="btn btn-sm" id="insTblCancel">Cancel</button>
          <button type="button" class="btn btn-primary btn-sm" id="insTblOk">✓ Insert Table</button>
        </div>
      </div>
    </div>
  `;
  const close = () => { modalRoot.innerHTML = ""; };
  modalRoot.querySelector("#insTblClose")?.addEventListener("click", close);
  modalRoot.querySelector("#insTblCancel")?.addEventListener("click", close);
  modalRoot.querySelector("#insTblB")?.addEventListener("click", (e) => { if (e.target.id === "insTblB") close(); });
  modalRoot.querySelector("#insTblOk")?.addEventListener("click", () => {
    rows = Math.max(1, Math.min(10, parseInt(modalRoot.querySelector("#insTblRows")?.value || "3", 10) || 3));
    cols = Math.max(1, Math.min(8, parseInt(modalRoot.querySelector("#insTblCols")?.value || "3", 10) || 3));
    hasHeader = Boolean(modalRoot.querySelector("#insTblHdr")?.checked);
    let html = "<table>";
    for (let r = 0; r < rows; r++) {
      html += "<tr>";
      for (let c = 0; c < cols; c++) {
        if (r === 0 && hasHeader) html += `<th>Col ${c + 1}</th>`;
        else html += `<td>${r === 0 ? `Cell ${c + 1}` : ""}</td>`;
      }
      html += "</tr>";
    }
    html += "</table><p></p>";
    editor.insertAdjacentHTML("beforeend", html);
    close();
    syncWriter();
    showToast(`📊 Inserted ${rows}×${cols} table!`);
  });
}

function modifyWriterTable(action, editor, syncWriter) {
  const cell = lastWriterCell && editor.contains(lastWriterCell)
    ? lastWriterCell
    : editor.querySelector("td, th");
  if (!cell) { showToast("⚠️ Click inside a table first!"); return; }
  const tr = cell.closest("tr");
  const table = cell.closest("table");
  if (!tr || !table) return;
  const colIdx = Array.from(tr.children).indexOf(cell);

  if (action === "addRowAbove" || action === "addRowBelow") {
    const newTr = document.createElement("tr");
    for (let i = 0; i < tr.children.length; i++) {
      const td = document.createElement("td");
      td.innerHTML = "&nbsp;";
      newTr.appendChild(td);
    }
    if (action === "addRowAbove") tr.parentNode.insertBefore(newTr, tr);
    else tr.parentNode.insertBefore(newTr, tr.nextSibling);
  } else if (action === "delRow") {
    const allRows = table.querySelectorAll("tr");
    if (allRows.length <= 1) table.remove();
    else tr.remove();
  } else if (action === "addColLeft" || action === "addColRight") {
    table.querySelectorAll("tr").forEach((r, rIdx) => {
      const isHdr = rIdx === 0 && r.children[0]?.tagName === "TH";
      const el = document.createElement(isHdr ? "th" : "td");
      el.innerHTML = isHdr ? "Header" : "&nbsp;";
      const ref = r.children[colIdx];
      if (action === "addColLeft") r.insertBefore(el, ref || null);
      else r.insertBefore(el, ref ? ref.nextSibling : null);
    });
  } else if (action === "delCol") {
    if (tr.children.length <= 1) table.remove();
    else table.querySelectorAll("tr").forEach((r) => { if (r.children[colIdx]) r.children[colIdx].remove(); });
  } else if (action === "toggleHeader") {
    const firstRow = table.querySelector("tr");
    if (firstRow) {
      const toTh = firstRow.children[0]?.tagName !== "TH";
      Array.from(firstRow.children).forEach((c) => {
        const repl = document.createElement(toTh ? "th" : "td");
        repl.innerHTML = c.innerHTML;
        c.replaceWith(repl);
      });
    }
  } else if (action === "delTable") {
    table.remove();
    writerInTable = false;
    lastWriterCell = null;
    ribbonTab = "home";
  }
  syncWriter();
  if (action === "delTable") render();
}

function openAboutOfficeModal() {
  modalRoot.innerHTML = `
    <div class="modal-backdrop" id="aboutOfficeBackdrop">
      <div class="modal-card" style="max-width:480px;text-align:left;">
        <div class="section-head" style="margin-bottom:8px;">
          <h2 style="margin:0;">💼 About Pixel Office Academy</h2>
          <button type="button" class="btn btn-sm" id="btnCloseAbout">✕</button>
        </div>
        <p style="font-size:13px;line-height:1.55;margin:0 0 10px;">
          A zero-dependency, offline-capable browser productivity suite &amp; learning academy supporting open <strong>.docx</strong>, <strong>.xlsx</strong>, <strong>.pptx</strong>, <strong>.sql</strong>, <strong>.csv</strong>, and <strong>.json</strong> files — built for students and families!
        </p>
        <div class="pixel-panel-soft" style="padding:10px 12px;margin-bottom:12px;font-family:var(--font-mono);font-size:12px;line-height:1.6;">
          <strong>Author:</strong> Jacob Beasley<br/>
          <strong>Copyright:</strong> © 2026 Jacob Beasley<br/>
          <strong>License:</strong> Apache License, Version 2.0 (see <code>LICENSE</code> &amp; <code>NOTICE</code>)
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;justify-content:flex-end;">
          <a class="btn btn-sm" href="https://jacobbeasley.github.io/family-quest-arcade/" style="text-decoration:none;">🕹️ Family Quest Arcade</a>
          <a class="btn btn-sm" href="./docs/index.html" target="_blank" rel="noopener" style="text-decoration:none;">📚 Docs</a>
          <a class="btn btn-primary btn-sm" href="https://github.com/jacobbeasley/pixel-office-academy" target="_blank" rel="noopener" style="text-decoration:none;">🐙 GitHub Repo</a>
        </div>
      </div>
    </div>
  `;
  const close = () => { modalRoot.innerHTML = ""; };
  modalRoot.querySelector("#btnCloseAbout")?.addEventListener("click", close);
  modalRoot.querySelector("#aboutOfficeBackdrop")?.addEventListener("click", (e) => { if (e.target.id === "aboutOfficeBackdrop") close(); });
}

function render() {
  const totalStars = state.profiles?.[0]?.totalStars || 0;
  const doneCount = (state.completedMissionIds || []).length;
  const isFlush = state.activeApp === "slides" || state.activeApp === "base";

  appEl.innerHTML = `
    <header class="office-dock no-print">
      <div class="office-topbar">
        <div class="office-tabs">
          <button type="button" class="office-tab${state.activeApp === "writer" ? " is-active" : ""}" data-switch-app="writer" title="Writer (.docx)">${ico("writer")}<span>Writer</span><span class="tab-ext"> (.docx)</span></button>
          <button type="button" class="office-tab${state.activeApp === "sheets" ? " is-active" : ""}" data-switch-app="sheets" title="Sheets (.xlsx)">${ico("sheets")}<span>Sheets</span><span class="tab-ext"> (.xlsx)</span></button>
          <button type="button" class="office-tab${state.activeApp === "slides" ? " is-active" : ""}" data-switch-app="slides" title="Slides (.pptx)">${ico("slides")}<span>Slides</span><span class="tab-ext"> (.pptx)</span></button>
          <button type="button" class="office-tab${state.activeApp === "base" ? " is-active" : ""}" data-switch-app="base" title="Base (.sql)">${ico("base")}<span>Base</span><span class="tab-ext"> (.sql)</span></button>
        </div>
        <div class="topbar-title-wrap">
          <input id="activeDocTitle" class="topbar-title-input" type="text" value="${esc(getActiveDocTitle())}" title="Rename File" />
        </div>
        <div class="office-utils">
          <button type="button" class="office-util-btn" id="btnToggleMissions" title="Toggle Guided Missions Panel">${ico("missions")}<span>${doneCount}/${MISSIONS.length}</span></button>
          <span class="office-star-badge" title="Total Stars">★${totalStars}</span>
          <a class="office-util-btn" href="./docs/index.html" target="_blank" rel="noopener" title="Help & Documentation">${ico("help")}<span class="util-lbl">Docs</span></a>
          <button type="button" class="office-util-btn" id="btnAboutOffice" title="About Pixel Office Academy & License">ℹ️<span class="util-lbl">About</span></button>
          <button type="button" class="office-util-btn" id="btnResetDemo" title="Reset Templates">${ico("reset")}</button>
        </div>
      </div>
      <div class="office-ribbon-tabs" id="officeRibbonTabs">
        ${renderRibbonTabs()}
      </div>
      <div class="office-ribbon" id="officeRibbon">
        ${renderDockedRibbon()}
      </div>
    </header>

    <div class="office-layout${showMissions ? "" : " missions-collapsed"}">
      <main class="office-main${isFlush ? " is-flush" : ""}">
        ${state.activeApp === "writer" ? renderWriterWorkspace() : state.activeApp === "sheets" ? renderSheetsWorkspace() : state.activeApp === "slides" ? renderSlidesWorkspace() : renderBaseWorkspace()}
      </main>
      ${renderMissionsPanel()}
    </div>
  `;

  bindEvents();
}

function bindEvents() {
  appEl.querySelectorAll("[data-switch-app]").forEach((b) => b.addEventListener("click", () => { state.activeApp = b.dataset.switchApp; selectedSlideItemId = null; writerInTable = false; lastWriterCell = null; ribbonTab = state.activeApp === "base" ? "views" : "home"; persist(true); }));
  appEl.querySelectorAll("[data-ribbon-tab]").forEach((b) => b.addEventListener("click", () => { ribbonTab = b.dataset.ribbonTab; render(); }));
  appEl.querySelector("#activeDocTitle")?.addEventListener("input", (e) => { setActiveDocTitle(e.target.value); persist(false); });
  appEl.querySelector("#btnToggleMissions")?.addEventListener("click", () => { showMissions = !showMissions; render(); });
  appEl.querySelector("#btnDismissMissions")?.addEventListener("click", () => { showMissions = false; render(); });
  appEl.querySelector("#btnAboutOffice")?.addEventListener("click", openAboutOfficeModal);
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
    const syncWriterCursorState = () => {
      const sel = window.getSelection();
      const node = sel?.anchorNode;
      const el = node ? (node.nodeType === 3 ? node.parentElement : node) : null;
      const cell = el && editor.contains(el) ? el.closest("td, th") : null;
      if (cell) lastWriterCell = cell;
      const nowInTable = Boolean(cell);
      writerInTable = nowInTable;
      const ctxTab = appEl.querySelector("#ctxTableTab");
      if (ctxTab) ctxTab.style.display = nowInTable ? "" : "none";
      const cmds = ["bold", "italic", "underline", "justifyLeft", "justifyCenter", "justifyRight", "insertUnorderedList", "insertOrderedList"];
      cmds.forEach((cmd) => {
        const btn = appEl.querySelector(`[data-cmd="${cmd}"]`);
        if (btn) {
          try { btn.classList.toggle("is-active", document.queryCommandState(cmd)); } catch {}
        }
      });
    };
    editor.addEventListener("input", () => { syncWriter(); syncWriterCursorState(); });
    editor.addEventListener("keyup", syncWriterCursorState);
    editor.addEventListener("mouseup", syncWriterCursorState);
    editor.addEventListener("focus", syncWriterCursorState);
    appEl.querySelectorAll("[data-cmd]").forEach((btn) => btn.addEventListener("click", () => { editor.focus(); document.execCommand(btn.dataset.cmd, false, btn.dataset.val || null); syncWriter(); syncWriterCursorState(); }));
    appEl.querySelector("#writerColor")?.addEventListener("input", (e) => { editor.focus(); document.execCommand("foreColor", false, e.target.value); syncWriter(); });
    appEl.querySelector("#writerHiColor")?.addEventListener("input", (e) => { editor.focus(); document.execCommand("hiliteColor", false, e.target.value); syncWriter(); });
    appEl.querySelector("#btnInsertTable")?.addEventListener("click", () => openInsertTableModal(editor, syncWriter));
    appEl.querySelectorAll("[data-tbl-act]").forEach((btn) => btn.addEventListener("click", () => modifyWriterTable(btn.dataset.tblAct, editor, syncWriter)));
    appEl.querySelector("#btnInsertCallout")?.addEventListener("click", () => { editor.insertAdjacentHTML("beforeend", `<div class="writer-stencil" data-stencil="callout">💡 Key Takeaway: Write your big idea here!</div><p></p>`); syncWriter(); });
    appEl.querySelector("#btnInsertSticker")?.addEventListener("click", () => { editor.insertAdjacentHTML("beforeend", `<div class="writer-stencil" data-stencil="sticker" style="display:flex;align-items:center;gap:10px;background:#fef3c7;border-color:#d97706;"><img src="./assets/sprites/heroes/june.png" width="44" height="44" style="image-rendering:pixelated;" /><span>⭐ Great Work! Keep writing!</span></div><p></p>`); syncWriter(); });
    appEl.querySelector("#btnExportDocx")?.addEventListener("click", () => {
      const bytes = exportDocx(state.writerHtml, { font: state.writerFont, size: state.writerSize, margin: state.writerMargin });
      downloadBlob(bytes, `${(state.writerTitle || "document").replace(/[^a-z0-9_-]/gi, "_")}.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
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

    // Drag-to-resize columns & rows (mouse + touch via Pointer Events)
    appEl.querySelectorAll("[data-col-resize]").forEach((handle) => {
      const col = handle.dataset.colResize;
      handle.addEventListener("dblclick", (e) => {
        e.stopPropagation();
        if (sheet.colWidths) delete sheet.colWidths[col];
        persist(true);
      });
      handle.addEventListener("pointerdown", (e) => {
        e.preventDefault();
        e.stopPropagation();
        const colEl = appEl.querySelector(`col[data-col-size="${col}"]`);
        if (!colEl) return;
        const startX = e.clientX;
        const startW = sheet.colWidths?.[col] || parseInt(colEl.style.width, 10) || 110;
        handle.classList.add("is-dragging");
        handle.setPointerCapture?.(e.pointerId);
        const onMove = (ev) => {
          const nextW = Math.max(48, Math.min(420, Math.round(startW + (ev.clientX - startX))));
          colEl.style.width = `${nextW}px`;
          if (!sheet.colWidths) sheet.colWidths = {};
          sheet.colWidths[col] = nextW;
        };
        const onUp = () => {
          handle.classList.remove("is-dragging");
          window.removeEventListener("pointermove", onMove);
          window.removeEventListener("pointerup", onUp);
          persist(false);
        };
        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
      });
    });

    appEl.querySelectorAll("[data-row-resize]").forEach((handle) => {
      const rowNum = Number(handle.dataset.rowResize);
      handle.addEventListener("dblclick", (e) => {
        e.stopPropagation();
        if (sheet.rowHeights) delete sheet.rowHeights[rowNum];
        persist(true);
      });
      handle.addEventListener("pointerdown", (e) => {
        e.preventDefault();
        e.stopPropagation();
        const trEl = appEl.querySelector(`tr[data-row-num="${rowNum}"]`);
        if (!trEl) return;
        const startY = e.clientY;
        const startH = sheet.rowHeights?.[rowNum] || parseInt(trEl.style.height, 10) || 30;
        handle.classList.add("is-dragging");
        handle.setPointerCapture?.(e.pointerId);
        const onMove = (ev) => {
          const nextH = Math.max(22, Math.min(200, Math.round(startH + (ev.clientY - startY))));
          trEl.style.height = `${nextH}px`;
          if (!sheet.rowHeights) sheet.rowHeights = {};
          sheet.rowHeights[rowNum] = nextH;
        };
        const onUp = () => {
          handle.classList.remove("is-dragging");
          window.removeEventListener("pointermove", onMove);
          window.removeEventListener("pointerup", onUp);
          persist(false);
        };
        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
      });
    });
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
      downloadBlob(exportPptx(state.slides, state.slidesTheme), `${(state.slidesTitle || "presentation").replace(/[^a-z0-9_-]/gi, "_")}.pptx`, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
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
        const onUp = () => {
          window.removeEventListener("pointermove", onMove);
          window.removeEventListener("pointerup", onUp);
          window.removeEventListener("pointercancel", onUp);
          persist(true);
        };
        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
        window.addEventListener("pointercancel", onUp);
      });
    });
    stage.querySelectorAll("[data-item-text]").forEach((ta) => {
      ta.addEventListener("focus", () => {
        const id = ta.dataset.itemText;
        if (selectedSlideItemId !== id) {
          selectedSlideItemId = id;
          stage.querySelectorAll("[data-item-id]").forEach((itemEl) => {
            itemEl.classList.toggle("is-selected", itemEl.dataset.itemId === id);
          });
          const ribbon = appEl.querySelector("#officeRibbon");
          if (ribbon) {
            const it = state.slides[activeSlideIdx].items.find((x) => x.id === id);
            const bgInp = ribbon.querySelector("#inpItemBg");
            if (bgInp && it?.bg && /^#[0-9a-f]{6}$/i.test(it.bg)) bgInp.value = it.bg;
            ribbon.querySelectorAll("#btnItemWider, #btnItemNarrow, #btnDelItem").forEach((b) => { b.disabled = false; });
          }
        }
      });
      ta.addEventListener("input", () => {
        const item = state.slides[activeSlideIdx].items.find((x) => x.id === ta.dataset.itemText);
        if (item) { item.text = ta.value; persist(false); }
      });
    });
  }

  // BASE
  if (state.activeApp === "base") {
    const tbl = state.db.tables[activeTableName];
    appEl.querySelector("#dbFileName")?.addEventListener("input", (e) => { state.dbTitle = e.target.value; persist(false); });
    appEl.querySelectorAll("[data-base-view]").forEach((b) => b.addEventListener("click", () => { baseSubView = b.dataset.baseView; render(); }));
    appEl.querySelectorAll("[data-db-table]").forEach((b) => b.addEventListener("click", () => { activeTableName = b.dataset.dbTable; dbSortCol = ""; dbSearch = ""; formRecordIdx = -1; render(); }));
    appEl.querySelectorAll("[data-del-row]").forEach((b) => b.addEventListener("click", () => { state.db.tables[activeTableName].rows.splice(Number(b.dataset.delRow), 1); persist(true); }));
    appEl.querySelector("#btnNewTable")?.addEventListener("click", openNewTableModal);

    // Inline Datasheet Search, Sort, Edit, Quick Add Row, Export CSV
    appEl.querySelector("#dbSearchInput")?.addEventListener("input", (e) => {
      const pos = e.target.selectionStart ?? e.target.value.length;
      dbSearch = e.target.value;
      render();
      const restored = appEl.querySelector("#dbSearchInput");
      if (restored) { restored.focus(); restored.setSelectionRange(pos, pos); }
    });
    appEl.querySelectorAll("[data-db-sort]").forEach((th) => th.addEventListener("click", () => {
      const col = th.dataset.dbSort;
      if (dbSortCol === col) dbSortAsc = !dbSortAsc;
      else { dbSortCol = col; dbSortAsc = true; }
      render();
    }));
    appEl.querySelectorAll("[data-db-edit-row]").forEach((inp) => inp.addEventListener("change", () => {
      const rIdx = Number(inp.dataset.dbEditRow);
      const colName = inp.dataset.dbEditCol;
      const colDef = tbl.columns.find((c) => c.name === colName);
      const raw = inp.value;
      tbl.rows[rIdx][colName] = (colDef && (colDef.type === "INTEGER" || colDef.type === "REAL") && raw !== "" && Number.isFinite(Number(raw))) ? Number(raw) : raw;
      persist(false);
      showToast(`✓ Updated ${activeTableName}.${colName}`);
    }));
    appEl.querySelector("#btnQuickAddRow")?.addEventListener("click", () => {
      const row = {};
      for (const c of tbl.columns) {
        if (c.pk && c.type === "INTEGER") {
          const maxId = tbl.rows.reduce((m, r) => Math.max(m, Number(r[c.name]) || 0), 0);
          row[c.name] = maxId + 1;
        } else {
          row[c.name] = c.type === "INTEGER" || c.type === "REAL" ? 0 : "";
        }
      }
      tbl.rows.push(row);
      state.flags.addedDbRow = true;
      persist(true);
    });
    appEl.querySelector("#btnExportCsv")?.addEventListener("click", () => {
      downloadBlob(new TextEncoder().encode(exportTableCsv(tbl)), `${activeTableName}.csv`, "text/csv");
      showToast(`📄 Exported ${activeTableName}.csv!`);
    });

    // Schema Designer bindings
    appEl.querySelector("#btnSchemaAddCol")?.addEventListener("click", () => {
      const cn = `field_${tbl.columns.length + 1}`;
      tbl.columns.push({ name: cn, type: "TEXT" });
      tbl.rows.forEach((r) => { r[cn] = ""; });
      persist(true);
    });
    appEl.querySelector("#btnDropActiveTable")?.addEventListener("click", () => {
      if (Object.keys(state.db.tables).length <= 1) return;
      delete state.db.tables[activeTableName];
      activeTableName = Object.keys(state.db.tables)[0];
      baseSubView = "tables";
      persist(true);
      showToast("🗑 Table deleted!");
    });
    appEl.querySelectorAll("[data-sch-name]").forEach((inp) => inp.addEventListener("change", () => {
      const i = Number(inp.dataset.schName);
      const oldName = tbl.columns[i].name;
      const newName = inp.value.trim().toLowerCase().replace(/[^a-z0-9_]/g, "_");
      if (!newName || newName === oldName) { render(); return; }
      tbl.columns[i].name = newName;
      tbl.rows.forEach((r) => { r[newName] = r[oldName]; delete r[oldName]; });
      persist(true);
    }));
    appEl.querySelectorAll("[data-sch-type]").forEach((sel) => sel.addEventListener("change", () => {
      tbl.columns[Number(sel.dataset.schType)].type = sel.value;
      persist(true);
    }));
    appEl.querySelectorAll("[data-sch-pk]").forEach((chk) => chk.addEventListener("change", () => {
      tbl.columns[Number(chk.dataset.schPk)].pk = chk.checked;
      persist(true);
    }));
    appEl.querySelectorAll("[data-sch-req]").forEach((chk) => chk.addEventListener("change", () => {
      tbl.columns[Number(chk.dataset.schReq)].notNull = chk.checked;
      persist(true);
    }));
    appEl.querySelectorAll("[data-sch-fk]").forEach((sel) => sel.addEventListener("change", () => {
      const col = tbl.columns[Number(sel.dataset.schFk)];
      if (sel.value && sel.value.includes(".")) {
        const [ft, fc] = sel.value.split(".");
        col.fk = { table: ft, column: fc };
      } else {
        delete col.fk;
      }
      persist(true);
    }));
    appEl.querySelectorAll("[data-sch-drop]").forEach((btn) => btn.addEventListener("click", () => {
      const i = Number(btn.dataset.schDrop);
      if (tbl.columns.length <= 1) return;
      const colName = tbl.columns[i].name;
      tbl.columns.splice(i, 1);
      tbl.rows.forEach((r) => { delete r[colName]; });
      persist(true);
    }));

    // Query Builder & SQL Studio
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

    // Form Navigator & Save/Update/Delete
    appEl.querySelector("#selFormTable")?.addEventListener("change", (e) => { activeTableName = e.target.value; formRecordIdx = -1; render(); });
    appEl.querySelector("#btnFormPrev")?.addEventListener("click", () => {
      if (tbl.rows.length === 0) return;
      formRecordIdx = formRecordIdx <= 0 ? tbl.rows.length - 1 : formRecordIdx - 1;
      render();
    });
    appEl.querySelector("#btnFormNext")?.addEventListener("click", () => {
      if (tbl.rows.length === 0) return;
      formRecordIdx = formRecordIdx < 0 || formRecordIdx >= tbl.rows.length - 1 ? 0 : formRecordIdx + 1;
      render();
    });
    appEl.querySelector("#btnFormNew")?.addEventListener("click", () => { formRecordIdx = -1; render(); });
    appEl.querySelector("#btnFormDel")?.addEventListener("click", () => {
      if (formRecordIdx >= 0 && formRecordIdx < tbl.rows.length) {
        tbl.rows.splice(formRecordIdx, 1);
        formRecordIdx = Math.min(formRecordIdx, tbl.rows.length - 1);
        persist(true);
        showToast("🗑 Record deleted!");
      }
    });
    appEl.querySelector("#dbEntryForm")?.addEventListener("submit", (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const row = {};
      for (const c of tbl.columns) {
        const v = fd.get(c.name);
        row[c.name] = (c.type === "INTEGER" || c.type === "REAL") && v !== "" ? Number(v) : String(v ?? "");
      }
      if (formRecordIdx >= 0 && formRecordIdx < tbl.rows.length) {
        tbl.rows[formRecordIdx] = row;
        persist(true);
        showToast(`💾 Updated record #${formRecordIdx + 1}!`);
      } else {
        tbl.rows.push(row);
        state.flags.addedDbRow = true;
        baseSubView = "tables";
        persist(true);
        showToast(`➕ Added record to "${activeTableName}"!`);
      }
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
    appEl.querySelector("#btnOpenImportWizard")?.addEventListener("click", openImportWizardModal);
    appEl.querySelector("#btnOpenExportModal")?.addEventListener("click", openExportDatasetModal);
    appEl.querySelector("#btnPrintBase")?.addEventListener("click", () => {
      if (baseSubView !== "dashboard") baseSubView = "report";
      render(); setTimeout(() => window.print(), 80);
    });
    appEl.querySelector("#btnPrintDash")?.addEventListener("click", () => window.print());

    // Dashboard Builder bindings
    appEl.querySelector("#dwType")?.addEventListener("change", (e) => { dashDraft.type = e.target.value; render(); });
    appEl.querySelector("#dwTitle")?.addEventListener("input", (e) => { dashDraft.title = e.target.value; });
    appEl.querySelector("#dwTable")?.addEventListener("change", (e) => { dashDraft.table = e.target.value; render(); });
    appEl.querySelector("#dwGroup")?.addEventListener("change", (e) => { dashDraft.groupCol = e.target.value; });
    appEl.querySelector("#dwAgg")?.addEventListener("change", (e) => { dashDraft.agg = e.target.value; render(); });
    appEl.querySelector("#dwVal")?.addEventListener("change", (e) => { dashDraft.valueCol = e.target.value; });
    appEl.querySelector("#dwColor")?.addEventListener("input", (e) => { dashDraft.color = e.target.value; });
    appEl.querySelector("#btnAddDashWidget")?.addEventListener("click", () => {
      const widgets = ensureDashboards();
      const autoTitle = dashDraft.title.trim() || `${dashDraft.agg} of ${dashDraft.agg === "COUNT" ? dashDraft.table : dashDraft.valueCol}${dashDraft.type !== "kpi" ? ` by ${dashDraft.groupCol}` : ""}`;
      widgets.push({
        id: `w_${Date.now()}`,
        type: dashDraft.type,
        title: autoTitle,
        table: dashDraft.table,
        groupCol: dashDraft.type === "kpi" ? "" : dashDraft.groupCol,
        valueCol: dashDraft.valueCol,
        agg: dashDraft.agg,
        color: dashDraft.color
      });
      dashDraft.title = "";
      persist(true);
      showToast(`📈 Added "${autoTitle}" widget!`);
    });
    appEl.querySelectorAll("[data-dw-left]").forEach((b) => b.addEventListener("click", () => {
      const i = Number(b.dataset.dwLeft);
      const w = ensureDashboards();
      if (i > 0) { [w[i - 1], w[i]] = [w[i], w[i - 1]]; persist(true); }
    }));
    appEl.querySelectorAll("[data-dw-right]").forEach((b) => b.addEventListener("click", () => {
      const i = Number(b.dataset.dwRight);
      const w = ensureDashboards();
      if (i < w.length - 1) { [w[i + 1], w[i]] = [w[i], w[i + 1]]; persist(true); }
    }));
    appEl.querySelectorAll("[data-dw-del]").forEach((b) => b.addEventListener("click", () => {
      const w = ensureDashboards();
      w.splice(Number(b.dataset.dwDel), 1);
      persist(true);
    }));
  }
}

window.addEventListener("keydown", (e) => {
  if (!(e.ctrlKey || e.metaKey)) return;
  const k = e.key.toLowerCase();
  if (k === "s") {
    e.preventDefault();
    if (state.activeApp === "writer") {
      const bytes = exportDocx(state.writerHtml, { font: state.writerFont, size: state.writerSize, margin: state.writerMargin });
      downloadBlob(bytes, `${(state.writerTitle || "document").replace(/[^a-z0-9_-]/gi, "_")}.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      state.flags.exportedDocx = true; persist(true); showToast("💾 Saved .docx (Ctrl+S)!");
    } else if (state.activeApp === "sheets") {
      const bytes = exportXlsx(state.sheets, (ref, _f, sCells) => evaluateCell(ref, sCells, new Set(), state.sheets));
      downloadBlob(bytes, `${(state.sheetTitle || "workbook").replace(/[^a-z0-9_-]/gi, "_")}.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      state.flags.exportedXlsx = true; persist(true); showToast("💾 Saved .xlsx (Ctrl+S)!");
    } else if (state.activeApp === "slides") {
      downloadBlob(exportPptx(state.slides, state.slidesTheme), `${(state.slidesTitle || "presentation").replace(/[^a-z0-9_-]/gi, "_")}.pptx`, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
      state.flags.exportedPptx = true; persist(true); showToast("💾 Saved .pptx (Ctrl+S)!");
    } else {
      openExportDatasetModal();
    }
  } else if (k === "p") {
    e.preventDefault();
    window.print();
  }
});

render();
