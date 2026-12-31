# 🗄️ Pixel Base Guide (`.sql` Relational Databases)

**Pixel Base** introduces relational tables, primary/foreign keys, SQL queries, data-entry forms, and printable summary reports!

![Pixel Base Workspace](./images/base.png)

## The 4 Studio Views
1. **📋 Tables (Datasheet View)**: Inspect the starter `heroes` and `quests` tables (linked by `heroes.id = quests.hero_id`), delete rows, or click **+ New Table** to create a new table.
2. **⚡ SQL Studio + Visual Query Builder**: Use the **🧩 Visual No-Code Query Builder** (pick Table, Filter Column/Op/Value, Sort By → click **✨ Build & Run**) to auto-generate real SQL, OR type custom SQL directly! Includes one-click starter chips for **Filter (`WHERE`)**, **Join Tables (`INNER JOIN`)**, and **Summary (`GROUP BY`)**.
3. **📝 Form (Data Entry)**: Pick any table and fill out a clean, typed form to insert a new record without writing SQL by hand.
4. **📊 Report (Printable)**: Choose the joined `heroes + quests` summary OR any individual table to generate a formatted report ready for **🖨️ Print**.

## SQL Cheat Sheet
```sql
-- 1. Filter and sort records
SELECT name, specialty, level
FROM heroes
WHERE level >= 6
ORDER BY level DESC;

-- 2. Join two related tables
SELECT heroes.name, quests.world, quests.stars
FROM heroes
INNER JOIN quests ON heroes.id = quests.hero_id
ORDER BY quests.stars DESC;

-- 3. Summarize with GROUP BY
SELECT hero_id, COUNT(*) AS runs, SUM(stars) AS total_stars
FROM quests
GROUP BY hero_id
ORDER BY total_stars DESC;
```

## Optional Pyodide SQLite Engine & `.sql` Portability
- Pixel Base boots instantly offline with its built-in relational SQL engine.
- Click **🐍 Pyodide SQLite** when online if you also want to load a full WebAssembly Python `sqlite3` runtime.
- Use **💾 Save .sql** and **📂 Open .sql** to export or import portable SQL database scripts!

## Base Training Missions (5 Missions · 11 ★)
1. **Add a Record**: Insert a new row using the **📝 Form** tab.
2. **Filter with `WHERE`**: Run a `SELECT ... WHERE ...` query.
3. **Relational `JOIN`**: Connect `heroes` and `quests` with `INNER JOIN`.
4. **`GROUP BY` Summary**: Aggregate stars using `GROUP BY` + `SUM` or `COUNT`.
5. **Export `.sql`**: Export a portable `.sql` database script.
