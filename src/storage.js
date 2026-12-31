import { evaluateMissions } from "./missions.js";
import { createStarterDatabase } from "./sql-engine.js";

export const STORAGE_KEY = "poa_office_state_v1";

export function defaultOfficeState() {
  return {
    version: 2,
    activeApp: "writer",
    showMissions: true,
    writerTitle: "My_First_Report",
    writerFont: "sans",
    writerSize: "16px",
    writerMargin: "normal",
    writerHtml: `<h1>My Adventure Report</h1><p>Welcome to <b>Pixel Office Academy</b>! Try editing this page, adjusting margins & fonts, adding a list, or exporting a real <b>.docx</b> file.</p>`,
    sheetTitle: "Lemonade_Stand_Workbook",
    activeSheetIdx: 0,
    chartType: "bar", // bar | line | pie
    sheets: [
      {
        name: "Sales",
        cells: {
          A1: "Category", B1: "Sales", C1: "Status",
          A2: "Drinks", B2: "18", C2: "Active",
          A3: "Snacks", B3: "14", C3: "Active",
          A4: "Drinks", B4: "22", C4: "Active",
          A5: "Snacks", B5: "16", C5: "Active",
          A6: "Total", B6: "=SUM(B2:B5)", C6: '=IF(B6>40,"Great!","Keep Going")'
        },
        formats: {
          A1: { bold: true, bg: "#fef3c7" }, B1: { bold: true, bg: "#fef3c7" }, C1: { bold: true, bg: "#fef3c7" },
          B2: { currency: true }, B3: { currency: true }, B4: { currency: true }, B5: { currency: true },
          B6: { bold: true, currency: true, bg: "#dcfce7" }
        }
      },
      {
        name: "Summary",
        cells: {
          A1: "Metric", B1: "Value",
          A2: "Sales Total", B2: "=Sales!B6",
          A3: "Drinks Only", B3: '=SUMIF(Sales!A2:A5,"Drinks",Sales!B2:B5)',
          A4: "Average Sale", B4: "=AVERAGE(Sales!B2:B5)"
        },
        formats: {
          A1: { bold: true, bg: "#dbeafe" }, B1: { bold: true, bg: "#dbeafe" },
          B2: { bold: true, currency: true }, B3: { currency: true }, B4: { currency: true }
        }
      }
    ],
    slidesTitle: "My_Awesome_Deck",
    slidesTheme: "cream",
    slides: [
      {
        id: "s1",
        items: [
          { id: "i1", kind: "title", text: "Welcome to Pixel Slides!", x: 10, y: 18, w: 80, h: 24, bg: "#fef3c7", color: "#1b2a4a" },
          { id: "i2", kind: "card", text: "Drag any box or add a Stencil from the toolbar above!", x: 15, y: 52, w: 70, h: 22, bg: "#ffffff", color: "#1b2a4a" }
        ]
      }
    ],
    flags: {},
    dbTitle: "Family_Quest_DB",
    db: createStarterDatabase(),
    dbSql: "SELECT heroes.name, quests.world, quests.stars FROM heroes INNER JOIN quests ON heroes.id = quests.hero_id ORDER BY quests.stars DESC;",
    completedMissionIds: [],
    profiles: [{ id: "office_learner", name: "Office Explorer", totalStars: 0 }]
  };
}

export function loadOfficeState(customStorage) {
  const store = customStorage || (typeof globalThis !== "undefined" ? globalThis.localStorage : null);
  if (!store) return defaultOfficeState();
  try {
    const raw = store.getItem(STORAGE_KEY);
    if (!raw) return defaultOfficeState();
    const parsed = JSON.parse(raw);
    const base = defaultOfficeState();
    const merged = { ...base, ...parsed, flags: { ...(parsed.flags || {}) } };
    // Migrate v1 single sheetCells -> v2 multi-sheet workbook cleanly!
    if (!Array.isArray(merged.sheets) || merged.sheets.length === 0) {
      merged.sheets = parsed.sheetCells
        ? [{ name: "Sheet1", cells: parsed.sheetCells, formats: parsed.sheetFormats || {} }]
        : base.sheets;
    }
    return merged;
  } catch {
    return defaultOfficeState();
  }
}

export function saveOfficeState(state, customStorage) {
  // Keep sheetCells mirrored to active sheet for mission checks
  const curSheet = state.sheets?.[state.activeSheetIdx || 0] || state.sheets?.[0];
  if (curSheet) state.sheetCells = curSheet.cells;
  const res = evaluateMissions(state);
  state.completedMissionIds = res.completedIds;
  state.profiles = [{ id: "office_learner", name: "Office Explorer", totalStars: res.totalStars }];
  const store = customStorage || (typeof globalThis !== "undefined" ? globalThis.localStorage : null);
  if (store) {
    try { store.setItem(STORAGE_KEY, JSON.stringify(state)); } catch {}
  }
  return res;
}
