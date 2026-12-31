import { loadOfficeState, saveOfficeState, defaultOfficeState } from "./storage.js";
import { MISSIONS } from "./missions.js";
import { evaluateCell } from "./formula-engine.js";
import { exportDocx, importDocx } from "./ooxml/docx.js";
import { exportXlsx, importXlsx } from "./ooxml/xlsx.js";
import { exportPptx, importPptx } from "./ooxml/pptx.js";
import { runSql, exportSqlScript, importSqlScript, createStarterDatabase } from "./sql-engine.js";
import { initPwa } from "./pwa.js";

initPwa();

const appEl = document.getElementById("app");
const modalRoot = document.getElementById("modalRoot");
let state = loadOfficeState();
let activeCell = "B5";
let activeSlideIdx = 0;
let selectedSlideItemId = null;
let baseSubView = "tables"; // tables | sql | form | report
let activeTableName = "heroes";
let lastSqlResult = null;
let pyodideInstance = null;
let pyodideStatus = "offline"; // offline | loading | ready

const COLS = ["A", "B", "C", "D", "E", "F", "G", "H"];
const ROWS = 14;

const SLIDE_THEMES = {
  cream: { name: "Classic Cream", bg: "linear-gradient(135deg,#fffdf7,#fef3c7)", ink: "#1b2a4a" },
  midnight: { name: "Midnight Arcade", bg: "linear-gradient(135deg,#1e293b,#0f172a)", ink: "#f8fafc" },
  emerald: { name: "Emerald Lab", bg: "linear-gradient(135deg,#ecfdf5,#d1fae5)", ink: "#064e3b" },
  plum: { name: "Royal Plum", bg: "linear-gradient(135deg,#faf5ff,#f3e8ff)", ink: "#3b0764" }
};

function esc(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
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

function persist(reRenderMissions = false) {
  const res = saveOfficeState(state);
  if (res.newlyCompleted.length > 0) {
    res.newlyCompleted.forEach((m) => showToast(`★ Mission Complete: ${m.title} (+${m.stars} ★)!`));
    render();
  } else if (reRenderMissions) {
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
  return `
    <div>
      <div class="office-toolbar no-print">
        <input id="writerFileName" class="pixel-input" type="text" value="${esc(state.writerTitle)}" style="width:155px;padding:4px 8px;font-size:12.5px;" title="Document File Name" />
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" data-cmd="formatBlock" data-val="H1" title="Heading 1">H1</button>
        <button type="button" class="btn btn-sm" data-cmd="formatBlock" data-val="H2" title="Heading 2">H2</button>
        <button type="button" class="btn btn-sm" data-cmd="formatBlock" data-val="P" title="Normal Text">P</button>
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" data-cmd="bold"><strong>B</strong></button>
        <button type="button" class="btn btn-sm" data-cmd="italic"><em>I</em></button>
        <button type="button" class="btn btn-sm" data-cmd="underline"><u>U</u></button>
        <input type="color" id="writerColor" value="#1b2a4a" title="Text Color" style="width:28px;height:28px;border:2px solid #1b2a4a;border-radius:6px;cursor:pointer;" />
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" data-cmd="justifyLeft" title="Align Left">⬅</button>
        <button type="button" class="btn btn-sm" data-cmd="justifyCenter" title="Center">↔</button>
        <button type="button" class="btn btn-sm" data-cmd="insertUnorderedList" title="Bullet List">• List</button>
        <button type="button" class="btn btn-sm" data-cmd="insertOrderedList" title="Numbered List">1. List</button>
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" id="btnInsertTable">⊞ Table</button>
        <button type="button" class="btn btn-sm" id="btnInsertCallout">💡 Callout</button>
        <button type="button" class="btn btn-sm" id="btnInsertSticker">⭐ Sticker</button>
        <span class="office-divider"></span>
        <button type="button" class="btn btn-primary btn-sm" id="btnExportDocx">💾 Save .docx</button>
        <label class="btn btn-sm" style="cursor:pointer;">📂 Open .docx<input type="file" id="inpOpenDocx" accept=".docx" hidden /></label>
        <button type="button" class="btn btn-gold btn-sm" id="btnPrintDoc">🖨️ Print</button>
      </div>

      <div id="writerEditor" class="writer-page" contenteditable="true" spellcheck="true">${state.writerHtml}</div>
      <div class="no-print" style="display:flex;justify-content:space-between;font-family:var(--font-mono);font-size:12px;color:var(--ink-muted);margin-top:6px;padding:0 4px;">
        <span id="writerStats">Words: ${words} · Characters: ${plain.length}</span>
        <span>Auto-saved to browser ✓</span>
      </div>
    </div>
  `;
}

function renderSheetsChart() {
  const rows = [];
  for (let r = 2; r <= 8; r++) {
    const label = String(state.sheetCells[`A${r}`] || "").trim();
    const val = Number(evaluateCell(`B${r}`, state.sheetCells));
    if (label && label.toLowerCase() !== "total" && Number.isFinite(val) && val > 0) {
      rows.push({ label: label.slice(0, 10), val });
    }
  }
  if (rows.length < 2) return "";
  const maxV = Math.max(...rows.map((x) => x.val), 1);
  const colors = ["#2563eb", "#10b981", "#f59e0b", "#ec4899", "#8b5cf6", "#0ea5e9"];
  return `
    <div class="pixel-panel-soft" style="padding:10px;margin-top:10px;">
      <div style="font-family:var(--font-mono);font-size:12px;font-weight:900;margin-bottom:6px;">📊 Live Column B Chart</div>
      <svg viewBox="0 0 ${Math.max(240, rows.length * 76)} 115" style="width:100%;max-height:130px;background:#fff;border:2px solid #1b2a4a;border-radius:8px;display:block;">
        ${rows.map((it, i) => {
          const h = Math.round((it.val / maxV) * 68);
          const x = 18 + i * 72;
          const y = 90 - h;
          return `<rect x="${x}" y="${y}" width="44" height="${h}" fill="${colors[i % colors.length]}" stroke="#1b2a4a" stroke-width="2"/>
                  <text x="${x + 22}" y="${y - 4}" text-anchor="middle" font-size="11" font-weight="bold" font-family="monospace">${it.val}</text>
                  <text x="${x + 22}" y="106" text-anchor="middle" font-size="10" font-family="monospace">${esc(it.label)}</text>`;
        }).join("")}
      </svg>
    </div>
  `;
}

function renderSheetsWorkspace() {
  const rawVal = state.sheetCells[activeCell] ?? "";
  return `
    <div>
      <div class="office-toolbar no-print">
        <input id="sheetFileName" class="pixel-input" type="text" value="${esc(state.sheetTitle)}" style="width:155px;padding:4px 8px;font-size:12.5px;" />
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" id="btnCellBold"><strong>B</strong></button>
        <button type="button" class="btn btn-sm" id="btnCellCurrency">$</button>
        <button type="button" class="btn btn-sm" id="btnCellPercent">%</button>
        <button type="button" class="btn btn-sm" id="btnCellFill">🎨 Fill</button>
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" data-fn="=SUM(B2:B4)">+ SUM</button>
        <button type="button" class="btn btn-sm" data-fn="=AVERAGE(B2:B4)">+ AVG</button>
        <button type="button" class="btn btn-sm" data-fn="=MAX(B2:B4)">+ MAX</button>
        <button type="button" class="btn btn-sm" data-fn='=IF(B5>40,"Great!","Keep Going")'>+ IF</button>
        <span class="office-divider"></span>
        <button type="button" class="btn btn-primary btn-sm" id="btnExportXlsx">💾 Save .xlsx</button>
        <label class="btn btn-sm" style="cursor:pointer;">📂 Open .xlsx<input type="file" id="inpOpenXlsx" accept=".xlsx" hidden /></label>
        <button type="button" class="btn btn-gold btn-sm" id="btnPrintSheet">🖨️ Print</button>
      </div>

      <div class="pixel-panel-soft no-print" style="display:flex;gap:8px;align-items:center;padding:6px 10px;margin-bottom:8px;">
        <span style="font-family:var(--font-mono);font-weight:900;background:#1b2a4a;color:#fff;padding:3px 8px;border-radius:6px;font-size:12px;">${activeCell}</span>
        <span style="font-family:var(--font-mono);font-weight:900;color:var(--ink-muted);">fx</span>
        <input id="formulaBar" class="pixel-input" type="text" value="${esc(rawVal)}" placeholder="Type text, number, or =SUM(B2:B4)..." style="flex:1;padding:4px 8px;font-size:13px;" />
      </div>

      <div class="sheet-wrap">
        <table class="sheet-table">
          <thead>
            <tr><th style="width:36px;">#</th>${COLS.map((c) => `<th>${c}</th>`).join("")}</tr>
          </thead>
          <tbody>
            ${Array.from({ length: ROWS }, (_, rIdx) => {
              const r = rIdx + 1;
              return `<tr><th>${r}</th>${COLS.map((c) => {
                const ref = `${c}${r}`;
                const isAct = ref === activeCell;
                const fmt = state.sheetFormats?.[ref] || {};
                let disp = evaluateCell(ref, state.sheetCells);
                if (fmt.currency && disp !== "" && Number.isFinite(Number(disp))) disp = `$${Number(disp).toFixed(2)}`;
                else if (fmt.percent && disp !== "" && Number.isFinite(Number(disp))) disp = `${Number(disp)}%`;
                const style = `${fmt.bold ? "font-weight:900;" : ""}${fmt.bg ? `background:${fmt.bg};` : ""}`;
                return `<td class="${isAct ? "is-active" : ""}" style="${style}" data-cell="${ref}">
                  <input class="sheet-cell-input" data-cell-input="${ref}" value="${esc(isAct ? (state.sheetCells[ref] ?? "") : disp)}" style="${fmt.bold ? "font-weight:900;" : ""}" />
                </td>`;
              }).join("")}</tr>`;
            }).join("")}
          </tbody>
        </table>
      </div>
      ${renderSheetsChart()}
    </div>
  `;
}

function renderSlidesWorkspace() {
  if (activeSlideIdx >= state.slides.length) activeSlideIdx = Math.max(0, state.slides.length - 1);
  const slide = state.slides[activeSlideIdx];
  const theme = SLIDE_THEMES[state.slidesTheme] || SLIDE_THEMES.cream;
  return `
    <div>
      <div class="office-toolbar no-print">
        <input id="slidesFileName" class="pixel-input" type="text" value="${esc(state.slidesTitle)}" style="width:145px;padding:4px 8px;font-size:12.5px;" />
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" id="btnAddSlide">+ Slide</button>
        <button type="button" class="btn btn-sm" id="btnDelSlide" ${state.slides.length <= 1 ? "disabled" : ""}>🗑 Slide</button>
        <select id="selSlideTheme" class="pixel-input" style="padding:4px 8px;font-size:12px;">
          ${Object.entries(SLIDE_THEMES).map(([k, v]) => `<option value="${k}"${k === state.slidesTheme ? " selected" : ""}>🎨 ${v.name}</option>`).join("")}
        </select>
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" data-stencil="title">T Title</button>
        <button type="button" class="btn btn-sm" data-stencil="sticky">📝 Sticky</button>
        <button type="button" class="btn btn-sm" data-stencil="star">⭐ Star</button>
        <button type="button" class="btn btn-sm" data-stencil="arrow">➔ Arrow</button>
        <button type="button" class="btn btn-sm" data-stencil="hero">🦸 Hero</button>
        ${selectedSlideItemId ? `<button type="button" class="btn btn-danger btn-sm" id="btnDelItem">✕ Item</button>` : ""}
        <span class="office-divider"></span>
        <button type="button" class="btn btn-gold btn-sm" id="btnPresentMode">▶ Present</button>
        <button type="button" class="btn btn-primary btn-sm" id="btnExportPptx">💾 Save .pptx</button>
        <label class="btn btn-sm" style="cursor:pointer;">📂 Open .pptx<input type="file" id="inpOpenPptx" accept=".pptx" hidden /></label>
        <button type="button" class="btn btn-sm" id="btnPrintSlides">🖨️ Print</button>
      </div>

      <div class="slides-editor-grid">
        <div class="slide-filmstrip no-print">
          ${state.slides.map((sl, idx) => {
            const firstTxt = sl.items?.[0]?.text || `Slide ${idx + 1}`;
            return `<button type="button" class="slide-thumb${idx === activeSlideIdx ? " is-active" : ""}" data-slide-idx="${idx}">
              <strong>#${idx + 1}</strong> ${esc(firstTxt.slice(0, 22))}
            </button>`;
          }).join("")}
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
            <thead>
              <tr>${tbl.columns.map((c) => `<th>${esc(c.name)} <span style="font-size:10px;opacity:0.7;">(${c.type})</span></th>`).join("")}<th class="no-print" style="width:48px;">Del</th></tr>
            </thead>
            <tbody>
              ${tbl.rows.map((r, idx) => `<tr>${tbl.columns.map((c) => `<td style="padding:5px 8px;">${esc(r[c.name] ?? "")}</td>`).join("")}<td class="no-print" style="text-align:center;"><button type="button" class="btn btn-danger btn-sm" data-del-row="${idx}" style="padding:2px 6px;">✕</button></td></tr>`).join("")}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else if (baseSubView === "sql") {
    bodyHtml = `
      <div class="pixel-panel" style="padding:12px;">
        <div class="hud-group no-print" style="margin-bottom:8px;flex-wrap:wrap;">
          <span style="font-family:var(--font-mono);font-size:12px;font-weight:900;">Starter Queries:</span>
          <button type="button" class="btn btn-sm" data-sql-preset="SELECT name, specialty, level FROM heroes WHERE level >= 6 ORDER BY level DESC;">Filter (WHERE)</button>
          <button type="button" class="btn btn-sm" data-sql-preset="SELECT heroes.name, quests.world, quests.stars FROM heroes INNER JOIN quests ON heroes.id = quests.hero_id ORDER BY quests.stars DESC;">Join Tables</button>
          <button type="button" class="btn btn-sm" data-sql-preset="SELECT hero_id, COUNT(*) AS runs, SUM(stars) AS total_stars FROM quests GROUP BY hero_id ORDER BY total_stars DESC;">Summary (GROUP BY)</button>
        </div>
        <textarea id="sqlInput" class="pixel-input" rows="4" style="width:100%;font-family:var(--font-mono);font-size:13px;box-sizing:border-box;margin-bottom:8px;">${esc(state.dbSql || "")}</textarea>
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px;">
          <button type="button" class="btn btn-primary btn-sm" id="btnRunSql">▶ Run SQL Query</button>
          <span style="font-family:var(--font-mono);font-size:12px;color:var(--ink-muted);">${esc(lastSqlResult?.message || "Ready to query!")}</span>
        </div>
        ${
          lastSqlResult && lastSqlResult.columns.length > 0
            ? `<div class="sheet-wrap"><table class="sheet-table"><thead><tr>${lastSqlResult.columns.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${lastSqlResult.rows.map((r) => `<tr>${lastSqlResult.columns.map((c) => `<td style="padding:5px 8px;">${esc(r[c] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`
            : ""
        }
      </div>
    `;
  } else if (baseSubView === "form") {
    bodyHtml = `
      <div class="pixel-panel" style="padding:14px;max-width:480px;">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
          <h3 style="font-family:var(--font-mono);margin:0;">📝 Data Entry Form: ${esc(activeTableName)}</h3>
          <select id="selFormTable" class="pixel-input" style="padding:4px 8px;font-size:12px;">
            ${tableNames.map((t) => `<option value="${esc(t)}"${t === activeTableName ? " selected" : ""}>${esc(t)}</option>`).join("")}
          </select>
        </div>
        <form id="dbEntryForm" style="display:flex;flex-direction:column;gap:8px;">
          ${tbl.columns.map((c) => `
            <label style="font-family:var(--font-mono);font-size:12px;font-weight:900;display:flex;flex-direction:column;gap:3px;">
              ${esc(c.name)} (${c.type}):
              <input class="pixel-input" name="${esc(c.name)}" type="${c.type === "INTEGER" || c.type === "REAL" ? "number" : "text"}" required style="padding:6px 8px;" />
            </label>
          `).join("")}
          <button type="submit" class="btn btn-primary" style="margin-top:6px;justify-content:center;">➕ Save Record to "${esc(activeTableName)}"</button>
        </form>
      </div>
    `;
  } else {
    // Printable Report View
    const summary = runSql(state.db, "SELECT heroes.name, quests.world, quests.stars FROM heroes INNER JOIN quests ON heroes.id = quests.hero_id ORDER BY quests.stars DESC;");
    const totalStars = summary.rows.reduce((s, r) => s + Number(r["quests.stars"] || r.stars || 0), 0);
    bodyHtml = `
      <div class="writer-page">
        <h1>🗄️ Database Summary Report: ${esc(state.dbTitle)}</h1>
        <p><strong>Tables:</strong> ${tableNames.join(", ")} · <strong>Joined Quest Records:</strong> ${summary.rows.length} · <strong>Total Stars Logged:</strong> ★ ${totalStars}</p>
        <table>
          <thead><tr>${summary.columns.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead>
          <tbody>${summary.rows.map((r) => `<tr>${summary.columns.map((c) => `<td>${esc(r[c] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody>
        </table>
      </div>
    `;
  }

  return `
    <div>
      <div class="office-toolbar no-print">
        <input id="dbFileName" class="pixel-input" type="text" value="${esc(state.dbTitle || "Family_Quest_DB")}" style="width:140px;padding:4px 8px;font-size:12.5px;" />
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm${baseSubView === "tables" ? " btn-primary" : ""}" data-base-view="tables">📋 Tables</button>
        <button type="button" class="btn btn-sm${baseSubView === "sql" ? " btn-primary" : ""}" data-base-view="sql">⚡ SQL Studio</button>
        <button type="button" class="btn btn-sm${baseSubView === "form" ? " btn-primary" : ""}" data-base-view="form">📝 Form</button>
        <button type="button" class="btn btn-sm${baseSubView === "report" ? " btn-primary" : ""}" data-base-view="report">📊 Report</button>
        <span class="office-divider"></span>
        <button type="button" class="btn btn-sm" id="btnPyodideSqlite" title="Optional: Load Python sqlite3 WASM engine">${pyodideStatus === "ready" ? "🐍 SQLite Ready" : pyodideStatus === "loading" ? "🐍 Loading..." : "🐍 Pyodide SQLite"}</button>
        <button type="button" class="btn btn-primary btn-sm" id="btnExportSql">💾 Save .sql</button>
        <label class="btn btn-sm" style="cursor:pointer;">📂 Open .sql<input type="file" id="inpOpenSql" accept=".sql,.txt" hidden /></label>
        <button type="button" class="btn btn-gold btn-sm" id="btnPrintBase">🖨️ Print</button>
      </div>
      ${bodyHtml}
    </div>
  `;
}

function openPresentOverlay() {
  state.flags.launchedPresent = true;
  persist(false);
  let pIdx = activeSlideIdx;
  const theme = SLIDE_THEMES[state.slidesTheme] || SLIDE_THEMES.cream;

  function drawPresent() {
    const sl = state.slides[pIdx];
    modalRoot.innerHTML = `
      <div class="present-overlay" id="presentRoot">
        <div class="slide-stage" style="max-width:960px;background:${theme.bg};color:${theme.ink};">
          ${(sl.items || []).map((it) => {
            const fontSz = it.kind === "title" ? "30px" : "20px";
            return `<div class="slide-item" style="left:${it.x}%;top:${it.y}%;width:${it.w}%;height:${it.h}%;background:${it.bg || "transparent"};color:${it.color || theme.ink};font-size:${fontSz};cursor:default;">
              ${it.img ? `<img src="${it.img}" alt="" style="max-height:100%;image-rendering:pixelated;" />` : esc(it.text)}
            </div>`;
          }).join("")}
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

function render() {
  const totalStars = state.profiles?.[0]?.totalStars || 0;
  const doneCount = (state.completedMissionIds || []).length;

  appEl.innerHTML = `
    <div class="hud-bar no-print">
      <div class="hud-group">
        <span class="hud-title">💼 PIXEL OFFICE ACADEMY</span>
        <button type="button" class="btn btn-sm${state.activeApp === "writer" ? " btn-primary" : ""}" data-switch-app="writer">📝 Writer (.docx)</button>
        <button type="button" class="btn btn-sm${state.activeApp === "sheets" ? " btn-primary" : ""}" data-switch-app="sheets">📊 Sheets (.xlsx)</button>
        <button type="button" class="btn btn-sm${state.activeApp === "slides" ? " btn-primary" : ""}" data-switch-app="slides">🎨 Slides (.pptx)</button>
        <button type="button" class="btn btn-sm${state.activeApp === "base" ? " btn-primary" : ""}" data-switch-app="base">🗄️ Base (.sql)</button>
      </div>
      <div class="hud-group">
        <button type="button" class="btn btn-sm" id="btnToggleMissions">🎓 Missions (${doneCount}/${MISSIONS.length})</button>
        <a class="btn btn-sm" href="./docs/index.html" target="_blank" rel="noopener" style="text-decoration:none;" title="Open Full Documentation & Training Course in a new tab">❓ Help / Docs</a>
        <span class="hud-pill hud-star-pill">★ ${totalStars}</span>
        <button type="button" class="btn btn-sm" id="btnResetDemo" title="Reset starter templates">↺ Reset</button>
      </div>
    </div>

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
  appEl.querySelectorAll("[data-switch-app]").forEach((b) => b.addEventListener("click", () => {
    state.activeApp = b.dataset.switchApp;
    selectedSlideItemId = null;
    persist(true);
  }));
  appEl.querySelector("#btnToggleMissions")?.addEventListener("click", () => {
    state.showMissions = !state.showMissions;
    persist(true);
  });
  appEl.querySelector("#btnResetDemo")?.addEventListener("click", () => {
    const keepMissions = state.completedMissionIds;
    const keepFlags = state.flags;
    state = { ...defaultOfficeState(), activeApp: state.activeApp, completedMissionIds: keepMissions, flags: keepFlags };
    persist(true);
    showToast("↺ Starter templates restored!");
  });

  // WRITER
  const editor = appEl.querySelector("#writerEditor");
  if (editor) {
    appEl.querySelector("#writerFileName")?.addEventListener("input", (e) => { state.writerTitle = e.target.value; persist(false); });
    const syncWriter = () => {
      state.writerHtml = editor.innerHTML;
      const plain = editor.innerText.trim();
      const words = plain ? plain.split(/\s+/).length : 0;
      const stEl = appEl.querySelector("#writerStats");
      if (stEl) stEl.textContent = `Words: ${words} · Characters: ${plain.length}`;
      persist(false);
    };
    editor.addEventListener("input", syncWriter);
    appEl.querySelectorAll("[data-cmd]").forEach((btn) => btn.addEventListener("click", () => {
      editor.focus();
      document.execCommand(btn.dataset.cmd, false, btn.dataset.val || null);
      syncWriter();
    }));
    appEl.querySelector("#writerColor")?.addEventListener("input", (e) => {
      editor.focus();
      document.execCommand("foreColor", false, e.target.value);
      syncWriter();
    });
    appEl.querySelector("#btnInsertTable")?.addEventListener("click", () => {
      editor.focus();
      editor.insertAdjacentHTML("beforeend", `<table><tr><th>Topic</th><th>Notes</th><th>Status</th></tr><tr><td>Item 1</td><td>Details...</td><td>Done</td></tr><tr><td>Item 2</td><td>Details...</td><td>Next</td></tr></table><p></p>`);
      syncWriter();
    });
    appEl.querySelector("#btnInsertCallout")?.addEventListener("click", () => {
      editor.insertAdjacentHTML("beforeend", `<div class="writer-stencil" data-stencil="callout">💡 Key Takeaway: Write your big idea here!</div><p></p>`);
      syncWriter();
    });
    appEl.querySelector("#btnInsertSticker")?.addEventListener("click", () => {
      editor.insertAdjacentHTML("beforeend", `<div class="writer-stencil" data-stencil="sticker" style="display:flex;align-items:center;gap:10px;background:#fef3c7;border-color:#d97706;"><img src="./assets/sprites/heroes/june.png" width="44" height="44" style="image-rendering:pixelated;" /><span>⭐ Great Work! Keep writing!</span></div><p></p>`);
      syncWriter();
    });
    appEl.querySelector("#btnExportDocx")?.addEventListener("click", () => {
      const bytes = exportDocx(state.writerHtml);
      downloadBlob(bytes, `${(state.writerTitle || "document").replace(/[^a-z0-9_-]/gi, "_")}.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
      state.flags.exportedDocx = true;
      persist(true);
      showToast("💾 Exported .docx file!");
    });
    appEl.querySelector("#inpOpenDocx")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        const html = await importDocx(await file.arrayBuffer());
        state.writerHtml = html;
        state.writerTitle = file.name.replace(/\.docx$/i, "");
        persist(true);
        showToast(`📂 Opened ${file.name}!`);
      } catch (err) {
        showToast(`⚠️ Could not open file: ${err.message}`);
      }
    });
    appEl.querySelector("#btnPrintDoc")?.addEventListener("click", () => window.print());
  }

  // SHEETS
  const fBar = appEl.querySelector("#formulaBar");
  if (fBar) {
    appEl.querySelector("#sheetFileName")?.addEventListener("input", (e) => { state.sheetTitle = e.target.value; persist(false); });
    const updateCellVal = (ref, val) => {
      state.sheetCells[ref] = val;
      persist(true);
    };
    fBar.addEventListener("keydown", (e) => { if (e.key === "Enter") { updateCellVal(activeCell, fBar.value); } });
    fBar.addEventListener("blur", () => { if (state.sheetCells[activeCell] !== fBar.value) updateCellVal(activeCell, fBar.value); });

    appEl.querySelectorAll("[data-cell-input]").forEach((inp) => {
      const ref = inp.dataset.cellInput;
      inp.addEventListener("focus", () => {
        if (activeCell !== ref) {
          activeCell = ref;
          render();
          appEl.querySelector(`[data-cell-input="${ref}"]`)?.focus();
        }
      });
      inp.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          updateCellVal(ref, inp.value);
        }
      });
      inp.addEventListener("blur", () => {
        if (ref === activeCell && (state.sheetCells[ref] ?? "") !== inp.value) updateCellVal(ref, inp.value);
      });
    });

    const toggleFmt = (key, val) => {
      if (!state.sheetFormats) state.sheetFormats = {};
      const cur = state.sheetFormats[activeCell] || {};
      state.sheetFormats[activeCell] = { ...cur, [key]: val !== undefined ? (cur[key] === val ? "" : val) : !cur[key] };
      persist(true);
    };
    appEl.querySelector("#btnCellBold")?.addEventListener("click", () => toggleFmt("bold"));
    appEl.querySelector("#btnCellCurrency")?.addEventListener("click", () => toggleFmt("currency"));
    appEl.querySelector("#btnCellPercent")?.addEventListener("click", () => toggleFmt("percent"));
    appEl.querySelector("#btnCellFill")?.addEventListener("click", () => toggleFmt("bg", "#fef3c7"));
    appEl.querySelectorAll("[data-fn]").forEach((b) => b.addEventListener("click", () => updateCellVal(activeCell, b.dataset.fn)));
    appEl.querySelector("#btnExportXlsx")?.addEventListener("click", () => {
      const bytes = exportXlsx(state.sheetCells, (f) => evaluateCell(activeCell, { ...state.sheetCells, [activeCell]: f }));
      downloadBlob(bytes, `${(state.sheetTitle || "spreadsheet").replace(/[^a-z0-9_-]/gi, "_")}.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      state.flags.exportedXlsx = true;
      persist(true);
      showToast("💾 Exported .xlsx spreadsheet!");
    });
    appEl.querySelector("#inpOpenXlsx")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        state.sheetCells = await importXlsx(await file.arrayBuffer());
        state.sheetTitle = file.name.replace(/\.xlsx$/i, "");
        persist(true);
        showToast(`📂 Opened ${file.name}!`);
      } catch (err) {
        showToast(`⚠️ Could not open file: ${err.message}`);
      }
    });
    appEl.querySelector("#btnPrintSheet")?.addEventListener("click", () => window.print());
  }

  // SLIDES
  const stage = appEl.querySelector("#slideStage");
  if (stage) {
    appEl.querySelector("#slidesFileName")?.addEventListener("input", (e) => { state.slidesTitle = e.target.value; persist(false); });
    appEl.querySelector("#btnAddSlide")?.addEventListener("click", () => {
      state.slides.push({
        id: `s_${Date.now()}`,
        items: [{ id: `i_${Date.now()}`, kind: "title", text: `Slide ${state.slides.length + 1} Title`, x: 10, y: 15, w: 80, h: 22, bg: "#dbeafe", color: "#1b2a4a" }]
      });
      activeSlideIdx = state.slides.length - 1;
      persist(true);
    });
    appEl.querySelector("#btnDelSlide")?.addEventListener("click", () => {
      if (state.slides.length <= 1) return;
      state.slides.splice(activeSlideIdx, 1);
      activeSlideIdx = Math.max(0, activeSlideIdx - 1);
      persist(true);
    });
    appEl.querySelector("#selSlideTheme")?.addEventListener("change", (e) => {
      state.slidesTheme = e.target.value;
      state.flags.changedTheme = true;
      persist(true);
    });
    appEl.querySelectorAll("[data-slide-idx]").forEach((b) => b.addEventListener("click", () => {
      activeSlideIdx = Number(b.dataset.slideIdx);
      selectedSlideItemId = null;
      render();
    }));

    const STENCILS = {
      title: { kind: "title", text: "New Heading", x: 15, y: 12, w: 70, h: 20, bg: "#fef3c7", color: "#1b2a4a", isStencil: true },
      sticky: { kind: "sticky", text: "📝 Quick Note!", x: 60, y: 20, w: 30, h: 28, bg: "#fde047", color: "#1b2a4a", isStencil: true },
      star: { kind: "star", text: "⭐ Key Idea!", x: 35, y: 40, w: 28, h: 22, bg: "#fef08a", color: "#92400e", isStencil: true },
      arrow: { kind: "arrow", text: "➔ Next Step", x: 25, y: 65, w: 32, h: 16, bg: "#bfdbfe", color: "#1e3a8a", isStencil: true },
      hero: { kind: "hero", text: "", img: "./assets/sprites/heroes/erica.png", x: 72, y: 58, w: 18, h: 32, bg: "transparent", isStencil: true }
    };
    appEl.querySelectorAll("[data-stencil]").forEach((b) => b.addEventListener("click", () => {
      const tpl = STENCILS[b.dataset.stencil];
      const item = { ...tpl, id: `st_${Date.now()}_${Math.floor(Math.random() * 999)}` };
      state.slides[activeSlideIdx].items.push(item);
      selectedSlideItemId = item.id;
      persist(true);
    }));
    appEl.querySelector("#btnDelItem")?.addEventListener("click", () => {
      const sl = state.slides[activeSlideIdx];
      sl.items = sl.items.filter((x) => x.id !== selectedSlideItemId);
      selectedSlideItemId = null;
      persist(true);
    });
    appEl.querySelector("#btnPresentMode")?.addEventListener("click", openPresentOverlay);
    appEl.querySelector("#btnExportPptx")?.addEventListener("click", () => {
      const bytes = exportPptx(state.slides);
      downloadBlob(bytes, `${(state.slidesTitle || "presentation").replace(/[^a-z0-9_-]/gi, "_")}.pptx`, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
      state.flags.exportedPptx = true;
      persist(true);
      showToast("💾 Exported .pptx presentation!");
    });
    appEl.querySelector("#inpOpenPptx")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        state.slides = await importPptx(await file.arrayBuffer());
        activeSlideIdx = 0;
        state.slidesTitle = file.name.replace(/\.pptx$/i, "");
        persist(true);
        showToast(`📂 Opened ${file.name}!`);
      } catch (err) {
        showToast(`⚠️ Could not open file: ${err.message}`);
      }
    });
    appEl.querySelector("#btnPrintSlides")?.addEventListener("click", () => window.print());

    // Drag & Drop Slide Items (Mouse + Touch)
    stage.querySelectorAll("[data-item-id]").forEach((el) => {
      const id = el.dataset.itemId;
      el.addEventListener("pointerdown", (e) => {
        selectedSlideItemId = id;
        if (e.target.tagName === "TEXTAREA") return;
        e.preventDefault();
        const rect = stage.getBoundingClientRect();
        const item = state.slides[activeSlideIdx].items.find((x) => x.id === id);
        if (!item) return;
        const startX = e.clientX, startY = e.clientY, origX = item.x, origY = item.y;
        const onMove = (ev) => {
          item.x = Math.max(0, Math.min(100 - item.w, origX + ((ev.clientX - startX) / rect.width) * 100));
          item.y = Math.max(0, Math.min(100 - item.h, origY + ((ev.clientY - startY) / rect.height) * 100));
          el.style.left = `${item.x}%`;
          el.style.top = `${item.y}%`;
        };
        const onUp = () => {
          window.removeEventListener("pointermove", onMove);
          window.removeEventListener("pointerup", onUp);
          persist(true);
        };
        window.addEventListener("pointermove", onMove);
        window.addEventListener("pointerup", onUp);
      });
    });
    stage.querySelectorAll("[data-item-text]").forEach((ta) => {
      ta.addEventListener("input", () => {
        const item = state.slides[activeSlideIdx].items.find((x) => x.id === ta.dataset.itemText);
        if (item) { item.text = ta.value; persist(false); }
      });
    });
  }

  // PIXEL BASE (SQL Database Studio)
  if (state.activeApp === "base") {
    appEl.querySelector("#dbFileName")?.addEventListener("input", (e) => { state.dbTitle = e.target.value; persist(false); });
    appEl.querySelectorAll("[data-base-view]").forEach((b) => b.addEventListener("click", () => { baseSubView = b.dataset.baseView; render(); }));
    appEl.querySelectorAll("[data-db-table]").forEach((b) => b.addEventListener("click", () => { activeTableName = b.dataset.dbTable; render(); }));
    appEl.querySelectorAll("[data-del-row]").forEach((b) => b.addEventListener("click", () => {
      state.db.tables[activeTableName].rows.splice(Number(b.dataset.delRow), 1);
      persist(true);
    }));
    appEl.querySelector("#btnNewTable")?.addEventListener("click", () => {
      const name = `notes_${Object.keys(state.db.tables).length + 1}`;
      runSql(state.db, `CREATE TABLE ${name} (id INTEGER, title TEXT, rating INTEGER); INSERT INTO ${name} (id, title, rating) VALUES (1, 'First Note', 5);`);
      activeTableName = name;
      persist(true);
      showToast(`📋 Created table "${name}"!`);
    });
    appEl.querySelectorAll("[data-sql-preset]").forEach((b) => b.addEventListener("click", () => {
      state.dbSql = b.dataset.sqlPreset;
      render();
    }));
    appEl.querySelector("#sqlInput")?.addEventListener("input", (e) => { state.dbSql = e.target.value; });
    appEl.querySelector("#btnRunSql")?.addEventListener("click", async () => {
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
      for (const c of tbl.columns) {
        const v = fd.get(c.name);
        row[c.name] = c.type === "INTEGER" || c.type === "REAL" ? Number(v) : String(v ?? "");
      }
      tbl.rows.push(row);
      state.flags.addedDbRow = true;
      baseSubView = "tables";
      persist(true);
      showToast(`➕ Added record to "${activeTableName}"!`);
    });
    appEl.querySelector("#btnPyodideSqlite")?.addEventListener("click", async () => {
      if (pyodideStatus !== "offline") return;
      pyodideStatus = "loading";
      render();
      try {
        const mod = await import("https://cdn.jsdelivr.net/pyodide/v0.27.5/full/pyodide.mjs");
        pyodideInstance = await mod.loadPyodide();
        await pyodideInstance.runPythonAsync("import sqlite3\nconn = sqlite3.connect(':memory:')");
        pyodideStatus = "ready";
        showToast("🐍 Pyodide SQLite3 engine loaded!");
      } catch {
        pyodideStatus = "offline";
        showToast("⚡ Using built-in offline SQL engine!");
      }
      render();
    });
    appEl.querySelector("#btnExportSql")?.addEventListener("click", () => {
      const dump = exportSqlScript(state.db);
      downloadBlob(new TextEncoder().encode(dump), `${(state.dbTitle || "database").replace(/[^a-z0-9_-]/gi, "_")}.sql`, "application/sql");
      state.flags.exportedSql = true;
      persist(true);
      showToast("💾 Exported .sql database script!");
    });
    appEl.querySelector("#inpOpenSql")?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        state.db = importSqlScript(await file.text());
        state.dbTitle = file.name.replace(/\.sql$/i, "");
        activeTableName = Object.keys(state.db.tables)[0] || "heroes";
        persist(true);
        showToast(`📂 Loaded ${file.name}!`);
      } catch (err) {
        showToast(`⚠️ SQL import error: ${err.message}`);
      }
    });
    appEl.querySelector("#btnPrintBase")?.addEventListener("click", () => {
      baseSubView = "report";
      render();
      setTimeout(() => window.print(), 80);
    });
  }
}

render();
