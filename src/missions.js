/**
 * 20 Live Auto-Checked Guided Office Academy Missions (5 Writer + 5 Sheets + 5 Slides + 5 Base)
 */

export const MISSIONS = [
  // Writer (5)
  {
    id: "w1", app: "writer", title: "1. Title & Bold", stars: 2,
    desc: "Add a Heading (H1 or H2) and make at least one word Bold!",
    check: (st) => /<h[12]\b/i.test(st.writerHtml) && /<(b|strong)\b/i.test(st.writerHtml)
  },
  {
    id: "w2", app: "writer", title: "2. Bullet List", stars: 2,
    desc: "Create a bulleted or numbered list with at least 2 items!",
    check: (st) => (st.writerHtml.match(/<li\b/gi) || []).length >= 2
  },
  {
    id: "w3", app: "writer", title: "3. Insert a Table", stars: 2,
    desc: "Click '+ Table' under the Insert tab to insert a structured data table into your document!",
    check: (st) => /<table\b/i.test(st.writerHtml)
  },
  {
    id: "w4", app: "writer", title: "4. Add a Stencil", stars: 2,
    desc: "Insert a Callout Box or 8-Bit Hero Sticker stencil into your page!",
    check: (st) => /data-stencil=/i.test(st.writerHtml)
  },
  {
    id: "w5", app: "writer", title: "5. Export .docx", stars: 3,
    desc: "Click '💾 Save .docx' to export a standard .docx document file!",
    check: (st) => Boolean(st.flags?.exportedDocx)
  },

  // Sheets (5)
  {
    id: "s1", app: "sheets", title: "1. Enter Data", stars: 2,
    desc: "Have at least 4 filled cells in your spreadsheet!",
    check: (st) => Object.values(st.sheetCells || {}).filter((v) => String(v).trim() !== "").length >= 4
  },
  {
    id: "s2", app: "sheets", title: "2. First =SUM()", stars: 2,
    desc: "Write a real =SUM(...) formula in any cell (like =SUM(B2:B5))!",
    check: (st) => Object.values(st.sheetCells || {}).some((v) => /^=SUM\(/i.test(String(v).trim()))
  },
  {
    id: "s3", app: "sheets", title: "3. =AVERAGE or =MAX", stars: 2,
    desc: "Use =AVERAGE(...) or =MAX(...) to analyze your numbers!",
    check: (st) => Object.values(st.sheetCells || {}).some((v) => /^=(AVERAGE|AVG|MAX|MIN)\(/i.test(String(v).trim()))
  },
  {
    id: "s4", app: "sheets", title: "4. Logic =IF()", stars: 2,
    desc: 'Write an =IF(...) formula (e.g., =IF(B6>20,"Profit!","Keep Selling"))!',
    check: (st) => Object.values(st.sheetCells || {}).some((v) => /^=IF\(/i.test(String(v).trim()))
  },
  {
    id: "s5", app: "sheets", title: "5. Export .xlsx", stars: 3,
    desc: "Click '💾 Save .xlsx' to export a standard .xlsx spreadsheet file!",
    check: (st) => Boolean(st.flags?.exportedXlsx)
  },

  // Slides (5)
  {
    id: "p1", app: "slides", title: "1. Multi-Slide Deck", stars: 2,
    desc: "Build a presentation with at least 2 slides!",
    check: (st) => (st.slides || []).length >= 2
  },
  {
    id: "p2", app: "slides", title: "2. Drag a Stencil", stars: 2,
    desc: "Add a Stencil (Sticky Note, Star, Arrow, or Hero) to any slide!",
    check: (st) => (st.slides || []).some((sl) => (sl.items || []).some((it) => it.isStencil))
  },
  {
    id: "p3", app: "slides", title: "3. Switch Theme", stars: 2,
    desc: "Change your slide deck's color theme!",
    check: (st) => Boolean(st.flags?.changedTheme)
  },
  {
    id: "p4", app: "slides", title: "4. Present Mode!", stars: 2,
    desc: "Click '▶ Present' to launch full-screen slideshow mode!",
    check: (st) => Boolean(st.flags?.launchedPresent)
  },
  {
    id: "p5", app: "slides", title: "5. Export .pptx", stars: 3,
    desc: "Click '💾 Save .pptx' to export a standard .pptx presentation file!",
    check: (st) => Boolean(st.flags?.exportedPptx)
  },

  // Base — Relational Database (5)
  {
    id: "d1", app: "base", title: "1. Add a Record", stars: 2,
    desc: "Use the '📝 Form' tab to add a brand-new row into any database table!",
    check: (st) => Boolean(st.flags?.addedDbRow)
  },
  {
    id: "d2", app: "base", title: "2. Filter with WHERE", stars: 2,
    desc: "Run a SELECT ... WHERE ... query in SQL Studio!",
    check: (st) => Boolean(st.flags?.ranWhereSql)
  },
  {
    id: "d3", app: "base", title: "3. Relational JOIN", stars: 2,
    desc: "Run an INNER JOIN query connecting the heroes and quests tables!",
    check: (st) => Boolean(st.flags?.ranJoinSql)
  },
  {
    id: "d4", app: "base", title: "4. GROUP BY Summary", stars: 2,
    desc: "Run a GROUP BY query with SUM or COUNT to summarize stars!",
    check: (st) => Boolean(st.flags?.ranGroupSql)
  },
  {
    id: "d5", app: "base", title: "5. Export .sql", stars: 3,
    desc: "Click '📤 Export Dataset' to export a portable .sql database script!",
    check: (st) => Boolean(st.flags?.exportedSql)
  }
];

export function evaluateMissions(state) {
  const completedIds = new Set(state.completedMissionIds || []);
  let newlyCompleted = [];
  for (const m of MISSIONS) {
    if (!completedIds.has(m.id) && m.check(state)) {
      completedIds.add(m.id);
      newlyCompleted.push(m);
    }
  }
  const totalStars = MISSIONS.filter((m) => completedIds.has(m.id)).reduce((s, m) => s + m.stars, 0);
  return { completedIds: Array.from(completedIds), newlyCompleted, totalStars };
}
