import { evaluateMissions } from "./missions.js";
import { createStarterDatabase } from "./sql-engine.js";

export const STORAGE_KEY = "poa_office_state_v1";

export function defaultOfficeState() {
  return {
    version: 1,
    activeApp: "writer",
    showMissions: true,
    writerTitle: "My_First_Report",
    writerHtml: `<h1>My Adventure Report</h1><p>Welcome to <b>Pixel Office Academy</b>! Try editing this page, adding a list, or exporting a real <b>.docx</b> file.</p>`,
    sheetTitle: "Lemonade_Stand_Budget",
    sheetCells: {
      A1: "Item", B1: "Sales ($)", C1: "Goal",
      A2: "Lemonade", B2: "18", C2: "20",
      A3: "Cookies", B3: "14", C3: "10",
      A4: "Brownies", B4: "22", C4: "15",
      A5: "Total", B5: "=SUM(B2:B4)", C5: '=IF(B5>40,"Great!","Keep Going")'
    },
    sheetFormats: { A1: { bold: true, bg: "#fef3c7" }, B1: { bold: true, bg: "#fef3c7" }, C1: { bold: true, bg: "#fef3c7" }, B2: { currency: true }, B3: { currency: true }, B4: { currency: true }, B5: { bold: true, currency: true, bg: "#dcfce7" } },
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
    return { ...defaultOfficeState(), ...parsed, flags: { ...(parsed.flags || {}) } };
  } catch {
    return defaultOfficeState();
  }
}

export function saveOfficeState(state, customStorage) {
  const res = evaluateMissions(state);
  state.completedMissionIds = res.completedIds;
  state.profiles = [{ id: "office_learner", name: "Office Explorer", totalStars: res.totalStars }];
  const store = customStorage || (typeof globalThis !== "undefined" ? globalThis.localStorage : null);
  if (store) {
    try { store.setItem(STORAGE_KEY, JSON.stringify(state)); } catch {}
  }
  return res;
}
