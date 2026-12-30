/* global Excel */
// "Download Data" deletes the sheets of an earlier download whose box is no longer ticked. Only sheets that are still
// exactly as the add-in writes them: one row, column, formula, chart, table or pivot of the user's own and it is kept.
// When a sheet's layout changes in taskpane.js or as-reported.js, change its check here too (else it is simply kept).

const FILL = "#bed1f8"; // the company name in A1 of every data sheet
const has = (v) => v !== "" && v !== null && v !== undefined;
const isFormula = (v) => typeof v === "string" && v.startsWith("=");
const width = (row) => { let n = row.length; while (n && !has(row[n - 1])) n--; return n; }; // up to the last filled cell
const only = (row, n) => width(row) === n && row.slice(0, n).every(has);

// Rows 3 onwards of the data sheets: blank rows, titles, and tables of a header row with data under it.
// kind(row) says what a row is: "title", "header", "text" (stands alone) or null (data, or not ours).
function tablesOnly(rows, kind) {
    let head = 0, before = "blank"; // width of the table we are in; what the row above was
    for (const row of rows) {
        const n = width(row);
        if (!n) { if (before === "title") return false; head = 0; before = "blank"; continue; }
        const k = kind(row, n);
        if (k === "header") { if (before === "data") return false; head = n; before = "header"; continue; }
        if (k && !head) { before = k; continue; }
        // A label such as "- Basic" can be stored by Excel as a formula; any other formula is the user's.
        if (!head || n > head || row.some((v, i) => isFormula(v) && !(i === 0 && /^=[-+]/.test(v)))) return false;
        before = "data";
    }
    return before !== "title";
}

const RS = "(All values in Rs. Cr)";
const financial = (names) => (rows) => tablesOnly(rows, (r, n) => {
    if (n === 2 && r[1] === RS && names.test(r[0])) return "title";
    if (r[0] === "Parameter") return r.slice(0, n).every(has) ? "header" : null;
    if (n !== 1) return null;
    return /^(Consolidated|Standalone)$/.test(r[0]) ? "title" : /^((Consolidated|Standalone) not available for this company|No data available)$/.test(r[0]) ? "text" : null;
});
const dataSheet = (check) => (g, fill) => {
    if (String(fill).toLowerCase() !== FILL || !has(g[0][0])) return "other";
    return only(g[0], 1) && !width(g[1] || []) && check(g.slice(2)) ? "ours" : "changed";
};
const mode = "( \\((IndAS|Detailed)\\))?$";

function indexSheet(g) {
    if ((g[4] || [])[0] !== "Model prepared by Go India Stocks") return "other";
    const ok = g.every((r, i) => {
        if (width(r) > 1) return false;
        const v = r[0];
        if (i === 1) return !has(v) || v === "GO INDIA STOCKS";
        if (i === 2) return v === "GO INDIA STOCKS";
        if (i === 3) return /^Company: /.test(v);
        if (i === 4) return true;
        if (i === 5) return /^Updated as of /.test(v);
        return !has(v) || (i > 6 && /^=HYPERLINK\("#'/.test(v));
    });
    return ok ? "ours" : "changed";
}

function asReportedSheet(g) {
    if (/^As Reported data (was removed|isn't available)/.test(g[0][0]) && g.length === 1 && only(g[0], 1)) return "ours"; // a line earlier test versions left
    if (!/^As reported by the company\./.test((g[1] || [])[0])) return "other";
    if (!only(g[0], 1) || !only(g[1], 1)) return "changed";
    const last = g[0].length - 1; // the hidden column with the row ids
    let table = "", head = 0;
    for (const row of g.slice(2)) {
        const id = String(row[last] ?? ""), cells = row.slice(0, last), n = width(cells);
        if (cells.some(isFormula)) return "changed";
        if (!n && !id) continue;
        if (/\|header$/.test(id)) { if (cells[0] !== "Particulars" || !only(cells, n)) return "changed"; table = id.slice(0, -6); head = n; continue; }
        if (id) { if (!table || !id.startsWith(table) || !/\|\d+$/.test(id) || n > head) return "changed"; continue; }
        if (cells[0] === "Source PDF, main page" && n <= head) continue;
        if (n === 1 && /, (Consolidated|Standalone)( \(₹ .+\))?$/.test(cells[0])) { table = ""; head = 0; continue; }
        return "changed";
    }
    return "ours";
}

const FINANCIAL = ["Key Financials", "Quarterly Data", "Annual Data", "Index"];
const CHECKS = {
    "Key Financials": dataSheet(financial(/^Key Financials$/)),
    "Quarterly Data": dataSheet(financial(new RegExp("^Quarterly P&L" + mode))),
    "Annual Data": dataSheet(financial(new RegExp("^(Balance Sheet|Cash Flows|Detailed P&L)" + mode))),
    Index: indexSheet,
    "Operational Data": dataSheet((rows) => tablesOnly(rows, (r, n) => (r[0] === "Metric" && r[1] === "Unit" && r.slice(0, n).every(has) ? "header" : n === 1 && !isFormula(r[0]) ? "title" : null))),
    "As Reported": asReportedSheet,
};

// "ours": exactly what the add-in wrote; "changed": the add-in's, with something of the user's; "other": not the add-in's
export const checkSheet = (name, grid, fill) => (grid.length && grid[0].length ? CHECKS[name](grid, fill) : "other");

async function look(context, names) {
    const out = { ours: [], changed: [] };
    const sheets = names.map((n) => [n, context.workbook.worksheets.getItemOrNullObject(n)]);
    await context.sync();
    const found = sheets.filter(([, s]) => !s.isNullObject).map(([n, s]) => {
        const used = s.getUsedRange(), a1 = s.getRange("A1");
        used.load("formulas,rowIndex,columnIndex");
        a1.load("format/fill/color");
        return { n, used, a1, extras: [s.charts, s.tables, s.pivotTables, s.shapes].map((c) => c.getCount()) };
    });
    await context.sync();
    for (const { n, used, a1, extras } of found) {
        let is = used.rowIndex || used.columnIndex ? "other" : checkSheet(n, used.formulas, a1.format.fill.color);
        const [charts, tables, pivots, shapes] = extras.map((c) => c.value);
        if (is === "ours" && (charts || tables || pivots || shapes > (n === "Index" ? 1 : 0))) is = "changed"; // Index has our logo
        if (out[is]) out[is].push(n);
    }
    return out;
}

// ticked: { financial, operational, asReported } -> { ours: [to delete], changed: [to keep, worth a word] }
export const planCleanup = (ticked) => Excel.run((context) => look(context, [
    ...(ticked.financial ? [] : FINANCIAL),
    ...(ticked.operational ? [] : ["Operational Data"]),
    ...(ticked.asReported ? [] : ["As Reported"]),
]));

// Deletes those of the sheets that are still ours, plus the hidden record that belongs to As Reported. Returns their names.
export const deleteSheets = (names, record) => Excel.run(async (context) => {
    const { ours } = await look(context, names);
    if (!ours.length) return [];
    const all = context.workbook.worksheets;
    all.load("items/name,items/visibility");
    await context.sync();
    if (!all.items.some((s) => s.visibility === "Visible" && !ours.includes(s.name))) all.add(); // a workbook needs one
    for (const s of all.items) {
        if (ours.includes(s.name)) s.delete();
        else if (s.name === record && ours.includes("As Reported")) { s.visibility = "Hidden"; s.delete(); } // very hidden can't be deleted
    }
    await context.sync();
    return ours;
});
