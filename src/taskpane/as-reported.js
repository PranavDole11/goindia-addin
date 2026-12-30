/* global Excel, Office */
// "As Reported" in Get Financials: the figures exactly as the company published them, on one sheet of their own. Clicking a
// figure there shows the PDF page it was taken from, with the number highlighted, in the task pane.
//
// Data:   GET /result_scraping/combined?fincode=            every figure with its filing and page
// Pages:  GET /wallet/as_reported_page?fincode&year&doc_type&page  one PDF page as a picture + where each figure is on it
// PDF:    source-pdf.html (repo root) shows the whole document in its own window
//
// How a clicked cell finds its source: every row carries an id ("QPL|C|12") in a hidden last column, and the period is
// read from its table's header above the cell, so sorting rows or inserting rows and columns does not break it. The sources are
// kept in a very hidden sheet of the same workbook, together with the company they belong to; the company selected in the
// pane plays no part. Only the As Reported sheet reacts to clicks.

const LIVE = "https://api.goindiastocks.com";
const PAGE_URL = `${LIVE}/wallet/as_reported_page`;
const VIEWER_URL = "https://goindia-addin.netlify.app/source-pdf.html"; // written into workbooks, so never versioned
const STORE = "_AsReportedSources";
const SHEET = "As Reported";
const TABLES = [ // in the order they are stacked on the sheet
    ["QPL", "Quarterly P&L"],
    ["HPL", "Half-year P&L"],
    ["FYPL", "Annual P&L"],
    ["BS", "Balance Sheet"],
    ["CF", "Cash Flow"],
];
const ROW_ID = /^(QPL|HPL|FYPL|BS|CF)\|[CS]\|\d+$/;
const BLUE = "#0563C1";
const HINT = "As reported by the company. With the GoIndia Stocks panel open, click a blue number to see its source PDF.";

// ── Small conversions (exported for the tests) ──

export function periodLabel(p) {
    const m = /^([A-Za-z]{3})(\d{2})_(\w+)$/.exec(p || "");
    if (!m) return String(p || "");
    const lead = { Q: "", H: m[1] === "Sep" ? "H1 " : "H2 ", "9M": "9M ", FY: "FY " }[m[3]];
    return `${lead === undefined ? m[3] + " " : lead}${m[1]} 20${m[2]}`;
}

// "(1,234)" -> -1234 shown as (1,234). A mark the company printed, as in "12.24*", stays visible through the number
// format, so the cell is still a number. Anything that is not a number stays text.
export function reportedNumber(text) {
    const raw = String(text ?? "").trim();
    if (/^[-–−][*#]*$/.test(raw)) return { value: 0, format: `#,##0;(#,##0);"${raw}"` };
    const m = /^(\(?)\s*([-−]?)\s*(?:₹|Rs\.?)?\s*(\d[\d,]*(?:\.(\d+))?|\.(\d+))\s*(%?)\s*(\)?)\s*(%?)\s*([*#^@$&]*)$/.exec(raw);
    if (!m || (m[1] === "(") !== (m[7] === ")")) return { value: raw, format: "@" };
    const percent = m[6] || m[8];
    let value = Number(m[3].replace(/,/g, "")) * (m[1] || m[2] ? -1 : 1);
    if (percent) value = Number((value / 100).toPrecision(12));
    const shown = "#,##0" + ((m[4] || m[5]) ? "." + "0".repeat((m[4] || m[5]).length) : "") + (percent ? "%" : "");
    const mark = m[9] ? `"${m[9]}"` : "";
    return { value, format: `${shown}${mark};(${shown})${mark};${shown}${mark}` };
}

const colLetter = (n) => { let s = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };

// The sheet as plain arrays: every table under the other (consolidated before standalone), the row ids, and the source of
// each figure. A header row carries its table's id too ("QPL|C|header").
export function layOut(data, company) {
    const tables = TABLES.flatMap(([type, name]) => ["C", "S"].map((mode) => {
        const t = (data.statements || []).find((s) => s.statement_type === type && s.mode === mode && s.data?.length);
        return t && { ...t, name };
    })).filter(Boolean);
    if (!tables.length) return null;
    const width = Math.max(...tables.map((t) => t.periods.length)) + 2; // label + periods + hidden id
    const values = [], formats = [], sources = [], blocks = [];
    const add = (cells = [], format = "@") => {
        values.push(Array.from({ length: width }, (_, i) => cells[i] ?? ""));
        formats.push(Array.from({ length: width }, (_, i) => (Array.isArray(format) ? format[i] ?? "@" : format)));
        return values.length; // the row's number on the sheet
    };
    add([company]);
    add([HINT]);
    for (const t of tables) {
        const scale = t.data.find((r) => r.Unit === "amount")?.scale;
        add();
        const title = add([`${t.name}, ${t.mode === "C" ? "Consolidated" : "Standalone"}${scale ? ` (₹ ${scale})` : ""}`]);
        const heads = ["Particulars", ...t.periods.map(periodLabel)];
        heads[width - 1] = `${t.statement_type}|${t.mode}|header`;
        const header = add(heads);
        const links = add(["Source PDF, main page"], "General");
        const block = { title, header, links, periods: t.periods.length, mainPages: [], rows: [] };
        const uses = t.periods.map(() => new Map());
        for (const r of t.data) {
            const id = `${t.statement_type}|${t.mode}|${r.row}`;
            const unit = r.Unit === "percent" ? " (%)" : r.Unit === "amount" && r.scale && scale && r.scale !== scale ? ` (₹ ${r.scale})` : "";
            const cells = [(r.perticular || "") + unit], format = ["@"];
            t.periods.forEach((p, i) => {
                const c = r[p];
                if (!c) { cells.push(""); format.push("General"); return; }
                const n = reportedNumber(c.value);
                cells.push(n.value);
                format.push(n.format);
                if (!c.page) return;
                sources.push([id, p, String(c.value), String(c.src ?? ""), String(c.src_type || "result"), String(c.page)]);
                const k = `${c.src}|${c.src_type || "result"}|${c.page}`;
                uses[i].set(k, (uses[i].get(k) || 0) + 1);
            });
            while (cells.length < width - 1) { cells.push(""); format.push("General"); }
            cells.push(id);
            block.rows.push({ row: add(cells, format), indent: Math.min(8, (r.depth || 0) + (r.parent_row == null ? 0 : 1)), top: r.parent_row == null });
        }
        block.mainPages = uses.map((u) => [...u].sort((a, b) => b[1] - a[1])[0]?.[0] || null); // the page most of the column came from
        blocks.push(block);
    }
    return { values, formats, sources, blocks, width };
}

export function viewerUrl(cite, base = VIEWER_URL) {
    const q = new URLSearchParams({ f: cite.fincode, y: cite.year, t: cite.type, p: cite.page });
    if (cite.box) q.set("b", cite.box.join(","));
    if (cite.what) q.set("w", cite.what);
    return `${base}?${q}`;
}

// The figure in the cell against the one the company printed.
export const wasChanged = (cell, reported) => {
    const { value } = reportedNumber(reported);
    if (typeof value === "number") return typeof cell !== "number" || Math.abs(cell - value) > 1e-9 * Math.max(1, Math.abs(value));
    return String(cell).trim() !== value;
};

// ── The source panel ──

const CSS = `
#arBar{position:fixed;left:12px;right:12px;bottom:12px;z-index:1140;display:flex;align-items:center;gap:10px;padding:9px 12px;background:#fff;border:1.5px solid #d6e5f5;border-radius:10px;box-shadow:0 8px 28px rgba(0,0,0,.25);font:11.5px Arial,sans-serif;color:#2c3744}
#arBar span{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
#arPanel{position:fixed;inset:0;z-index:1145;display:flex;flex-direction:column;background:#fff;font-family:Arial,sans-serif;color:#2c3744}
#arPanel[hidden],#arBar[hidden],#arPanel [hidden]{display:none!important}
.ar-top{display:flex;align-items:center;justify-content:space-between;padding:10px 14px;background:#173760;border-bottom:2px solid #d80404;color:#fff;font-size:13px;font-weight:700}
.ar-head{padding:9px 14px;border-bottom:1px solid #d6e5f5;font-size:11.5px;line-height:1.5}.ar-row{display:flex;align-items:baseline;justify-content:space-between;gap:12px}.ar-line{flex:1;min-width:0;overflow-wrap:anywhere;font-size:13px;font-weight:700;color:#173760}.ar-val{flex:none;max-width:60%;text-align:right}.ar-src{color:#55606e}
.ar-note{margin-top:6px;padding:6px 9px;border-radius:7px;background:#fff8e5;border:1px solid #f3dcc9;color:#5a4a30;font-size:11px}
.ar-view{flex:1;min-height:0;overflow:auto;position:relative;background:#e9edf2;cursor:grab;touch-action:none}.ar-view:active{cursor:grabbing}
.ar-page{position:relative;margin:0 auto;background:#fff;user-select:none}.ar-page img{display:block;width:100%;height:100%}
.ar-hl{position:absolute;background:rgba(255,213,0,.38);mix-blend-mode:multiply;box-shadow:0 0 0 2px rgba(255,213,0,.38),0 0 0 4px #e08600}
.ar-wait{position:absolute;inset:40px 16px auto;text-align:center;font-size:12px;color:#55606e}
.ar-foot{display:flex;gap:6px;padding:9px 14px;border-top:1px solid #d6e5f5}
#arPanel button,#arBar button{width:auto;min-width:0;margin:0;padding:6px 10px;border:1.5px solid #d6e5f5;border-radius:7px;background:#fff;color:#173760;box-shadow:none;transform:none;font:700 11px Arial,sans-serif;cursor:pointer;white-space:nowrap}
#arPanel button:hover,#arBar button:hover{background:#f0f5ff}#arPanel .ar-main,#arBar .ar-main{background:#173760;border-color:#173760;color:#fff}#arPanel .ar-main:hover,#arBar .ar-main:hover{background:#21497e}.ar-foot .ar-main{margin-left:auto}
#arPanel .ar-close,#arBar .ar-close,#arPanel .ar-close:hover,#arBar .ar-close:hover{border:none;background:none;padding:0 2px;font-size:18px;line-height:1;color:inherit}`;

const make = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text) e.textContent = text; return e; };
const button = (text, title, cls, onclick) => { const b = make("button", cls, text); b.type = "button"; b.title = title; b.setAttribute("aria-label", title); b.onclick = onclick; return b; };

export class SourcePanel {
    constructor({ loadPage, onOpenPdf }) {
        this.loadPage = loadPage;
        this.cite = this.page = null;
        this.zoom = 1;
        const r = (this.root = make("section")); r.id = "arPanel"; r.hidden = true; r.setAttribute("aria-label", "Source of the selected number");
        const top = make("div", "ar-top"); top.append(make("span", "", "Source"), button("×", "Close", "ar-close", () => this.close()));
        const head = make("div", "ar-head"); head.setAttribute("aria-live", "polite");
        const row = make("div", "ar-row"); row.append((this.line = make("div", "ar-line")), (this.value = make("div", "ar-val")));
        head.append(row, (this.src = make("div", "ar-src")), (this.note = make("div", "ar-note")));
        const v = (this.view = make("div", "ar-view"));
        v.append((this.sheet = make("div", "ar-page")), (this.wait = make("div", "ar-wait")));
        this.sheet.append((this.img = make("img")), (this.hl = make("div", "ar-hl"))); this.img.draggable = false;
        const foot = make("div", "ar-foot");
        this.fitBtn = button("Whole page", "Show the whole page or go back to the number", "", () => (this.whole ? this.focus() : this.fit()));
        this.zoomBtns = [button("−", "Zoom out", "", () => this.setZoom(this.zoom / 1.3)), button("+", "Zoom in", "", () => this.setZoom(this.zoom * 1.3)), this.fitBtn];
        foot.append(...this.zoomBtns, button("Open full PDF", "Open the whole document in its own window", "ar-main", () => onOpenPdf(this.cite)));
        r.append(top, head, v, foot);
        let from = null;
        v.onpointerdown = (e) => { if (e.button) return; from = [e.clientX, e.clientY, v.scrollLeft, v.scrollTop]; v.setPointerCapture?.(e.pointerId); };
        v.onpointermove = (e) => { if (from) { v.scrollLeft = from[2] - e.clientX + from[0]; v.scrollTop = from[3] - e.clientY + from[1]; } };
        v.onpointerup = v.onpointercancel = () => { from = null; };
        r.addEventListener("keydown", (e) => { if (e.key === "Escape") this.close(); });
        if (window.ResizeObserver) new ResizeObserver(() => { if (this.page && !r.hidden) (this.whole ? this.fit() : this.focus()); }).observe(v);
    }
    close() { this.root.hidden = true; this.cite = null; }
    // cite: { fincode, year, type, page, id, line, period, value, source, changed }
    async show(cite) {
        const key = (c) => c && [c.fincode, c.year, c.type, c.page].join("|");
        const same = this.page && key(this.cite) === key(cite);
        this.cite = cite;
        this.root.hidden = false;
        this.line.textContent = cite.line || "Total";
        this.value.textContent = `${cite.period}  ·  ${cite.value}`;
        this.src.textContent = `${cite.source}  ·  page ${cite.page}`;
        const say = (t) => { this.note.textContent = t; this.note.hidden = !t; };
        const changed = cite.changed ? `This number was changed in the sheet. The company reported ${cite.value}.` : "";
        say(changed);
        if (!same) {
            this.page = null;
            this.sheet.hidden = true;
            this.wait.hidden = false;
            this.wait.textContent = "Loading the page…";
            this.zoomBtns.forEach((b) => { b.disabled = true; });
            const slow = setTimeout(() => { if (this.cite === cite && !this.page) this.wait.textContent = "Still loading. The first page of a filing can take up to half a minute."; }, 5000);
            let page = null;
            try { page = await this.loadPage(cite); } catch (e) { console.warn("[As Reported] page:", e.message); }
            clearTimeout(slow);
            if (this.cite !== cite) return; // another number was clicked meanwhile
            if (!page) { this.wait.textContent = "Couldn't load this page. Try again, or use Open full PDF."; return; }
            this.page = page;
            this.img.src = page.image;
            this.img.alt = `${cite.source}, page ${cite.page}`;
            this.wait.hidden = true;
            this.sheet.hidden = false;
            this.zoomBtns.forEach((b) => { b.disabled = false; });
        }
        const hit = this.page.boxes?.[cite.id];
        cite.box = hit && hit[0] === cite.value ? hit[1] : null; // a page made from newer data must not mark another number
        this.hl.hidden = !cite.box;
        if (cite.box) {
            const [a, b, c, d] = cite.box;
            Object.assign(this.hl.style, { left: `${a * 100}%`, top: `${b * 100}%`, width: `${(c - a) * 100}%`, height: `${(d - b) * 100}%` });
        } else if (!changed) say("The number is on this page, but its exact place isn't known.");
        if (cite.box) this.focus(same); else this.fit();
    }
    size(z) {
        const w = this.view.clientWidth;
        this.zoom = Math.min(6, Math.max(0.3, z));
        this.sheet.style.width = `${w * this.zoom}px`;
        this.sheet.style.height = `${(w * this.zoom * this.page.height) / this.page.width}px`;
        this.whole = false;
        this.fitBtn.textContent = "Whole page";
    }
    setZoom(z) { // around the middle of what is visible
        const v = this.view, s = this.sheet, x = (v.scrollLeft + v.clientWidth / 2) / s.offsetWidth, y = (v.scrollTop + v.clientHeight / 2) / s.offsetHeight;
        this.size(z);
        v.scrollLeft = x * s.offsetWidth - v.clientWidth / 2;
        v.scrollTop = y * s.offsetHeight - v.clientHeight / 2;
    }
    fit() {
        const v = this.view;
        this.size(Math.min(1, (v.clientHeight * this.page.width) / (this.page.height * v.clientWidth)) || 1);
        v.scrollTop = v.scrollLeft = 0;
        this.whole = true;
        if (this.cite?.box) this.fitBtn.textContent = "Back to number";
    }
    focus(smooth) {
        if (!this.cite?.box) return this.fit();
        const v = this.view, s = this.sheet, [a, b, c, d] = this.cite.box, target = this.page.width > this.page.height ? 1150 : 875;
        this.size(Math.max(1, target / (v.clientWidth || 350)) / 1.69); // two steps of the − button out from full-size print
        const calm = window.matchMedia?.("(prefers-reduced-motion: reduce)").matches;
        v.scrollTo?.({ left: ((a + c) / 2) * s.offsetWidth - v.clientWidth / 2, top: ((b + d) / 2) * s.offsetHeight - v.clientHeight / 2, behavior: smooth && !calm ? "smooth" : "auto" });
    }
}

// ── The feature ──

// headers: () => request headers; warn: shows a message in the pane; busy: runs a function while background polling is paused
export function setupAsReported({ headers, warn, busy = (f) => f() }) {
    const el = (id) => document.getElementById(id);
    const check = el("asReportedCheck"), status = el("asReportedStatus"), toggle = el("dropdownToggle");

    // ── Loading ──
    let kept = null; // { fincode, promise } - the last company, so that ticking the box already starts the download
    const loadData = (fincode) => {
        if (kept?.fincode === String(fincode)) return kept.promise;
        const promise = (async () => {
            const res = await fetch(`${LIVE}/result_scraping/combined?fincode=${encodeURIComponent(fincode)}`, { headers: headers() });
            if (res.status === 404) return null;
            if (!res.ok) throw new Error(`error ${res.status}`);
            const data = await res.json();
            return TABLES.some(([t]) => data.statements?.some((s) => s.statement_type === t && s.data?.length)) ? data : null;
        })();
        const mine = (kept = { fincode: String(fincode), promise });
        promise.catch(() => { if (kept === mine) kept = null; });
        return promise;
    };
    const pages = new Map();
    const loadPage = (c) => {
        const q = new URLSearchParams({ fincode: c.fincode, year: c.year, doc_type: c.type, page: c.page }).toString();
        if (!pages.has(q)) {
            if (pages.size > 40) pages.delete(pages.keys().next().value);
            const p = fetch(`${PAGE_URL}?${q}`, { headers: headers() }).then((r) => { if (!r.ok) throw new Error(`error ${r.status}`); return r.json(); });
            p.catch(() => pages.delete(q));
            pages.set(q, p);
        }
        return pages.get(q);
    };

    const showStatus = async () => {
        const fincode = toggle.dataset.value, name = toggle.value;
        status.hidden = true;
        if (!check.checked || !fincode) return;
        try {
            const data = await loadData(fincode);
            if (data || !check.checked || toggle.dataset.value !== fincode) return;
            status.textContent = `As Reported data isn't available for ${name} yet.`;
            status.hidden = false;
        } catch (e) { /* the download itself reports it */ }
    };
    check.addEventListener("change", showStatus);
    document.addEventListener("goia:company-selected", showStatus);

    // ── The workbook's own record: what the As Reported sheet holds now ──
    let filled = []; // sheets with data, for the Index sheet
    let store = null; // { stamp, meta, map } - the sources, read once
    const readMeta = async (context) => {
        const s = context.workbook.worksheets.getItemOrNullObject(STORE);
        await context.sync();
        if (s.isNullObject) return null;
        const a1 = s.getRange("A1");
        a1.load("values");
        await context.sync();
        try { return JSON.parse(a1.values[0][0]); } catch (e) { return null; }
    };

    // Before a download with As Reported ticked: what the user should agree to, or null when nothing of value is replaced.
    const replaceText = async (fincode, company) => {
        const name = String(company).replace(/\.$/, ""); // "... Ltd." ends the sentences below
        let meta = null, there = false;
        try {
            await Excel.run(async (context) => {
                meta = await readMeta(context);
                const s = context.workbook.worksheets.getItemOrNullObject(SHEET);
                await context.sync();
                there = !s.isNullObject;
            });
        } catch (e) { console.warn("[As Reported] record:", e.message); }
        filled = there ? meta?.sheets || [] : [];
        if (!check.checked || !there) return null;
        if (!meta) return `This workbook already has a sheet named "${SHEET}". Everything on it will be replaced with the As Reported data of ${name}. To keep it, cancel and rename it first.`;
        if (!filled.length || String(meta.fincode) === String(fincode)) return null;
        return `The As Reported data of ${meta.name} will be replaced with that of ${name}. Formulas that use the As Reported sheet may point to different items.`;
    };

    // Empties the sheet and returns it, or null when there is none.
    const clearSheet = async (context) => {
        const s = context.workbook.worksheets.getItemOrNullObject(SHEET);
        await context.sync();
        if (s.isNullObject) return null;
        s.getUsedRange().clear();
        s.getRange("A:AZ").columnHidden = false; // not s.getRange(): Excel can refuse to unhide a whole sheet at once
        return s;
    };

    const writeStore = async (context, meta, sources) => {
        let s = context.workbook.worksheets.getItemOrNullObject(STORE);
        await context.sync();
        if (s.isNullObject) s = context.workbook.worksheets.add(STORE);
        else { s.visibility = "Visible"; s.getUsedRange().clear(); } // a very hidden sheet can't take every change
        s.getRange("A1").numberFormat = [["@"]];
        s.getRange("A1").values = [[JSON.stringify(meta)]];
        if (sources.length) {
            const r = s.getRange(`A2:F${sources.length + 1}`);
            r.numberFormat = "@"; // one value for the whole range
            r.values = sources;
        }
        s.visibility = "VeryHidden";
        store = null;
        filled = meta.sheets;
        await context.sync();
    };

    const writeSheet = (sheet, plan, meta) => {
        const last = colLetter(plan.width), rows = plan.values.length;
        const all = sheet.getRange(`A1:${last}${rows}`);
        all.numberFormat = plan.formats; // before the values: "Sep 2026" and "- Basic" must stay text
        all.values = plan.values;
        const name = sheet.getRange("A1");
        name.format.font.bold = true; name.format.font.size = 14; name.format.fill.color = "#bed1f8";
        sheet.getRange("A2").format.font.color = "#55606e";
        sheet.getRange("A:A").format.columnWidth = 290;
        sheet.getRange(`B:${colLetter(plan.width - 1)}`).format.columnWidth = 78;
        for (const b of plan.blocks) {
            const end = colLetter(b.periods + 1), first = b.rows[0].row, stop = b.rows[b.rows.length - 1].row;
            const title = sheet.getRange(`A${b.title}`);
            title.format.font.bold = true; title.format.font.size = 14; title.format.fill.color = "#d9ead3";
            const head = sheet.getRange(`A${b.header}:${end}${b.header}`);
            head.format.font.bold = true; head.format.fill.color = "#e0e0e0";
            sheet.getRange(`B${b.header}:${end}${b.links}`).format.horizontalAlignment = "Right";
            const note = sheet.getRange(`A${b.links}`);
            note.format.font.color = "#55606e"; note.format.font.size = 9;
            b.mainPages.forEach((k, i) => {
                if (!k) return;
                const [year, type, page] = k.split("|"), cell = sheet.getRange(`${colLetter(i + 2)}${b.links}`);
                cell.hyperlink = { address: viewerUrl({ fincode: meta.fincode, year, type, page }), textToDisplay: `PDF p.${page}`, screenTip: `${meta.labels[`${year}_${type}`] || year}, page ${page}` };
                cell.format.font.size = 9;
            });
            const nums = sheet.getRange(`B${first}:${end}${stop}`);
            nums.format.font.color = BLUE; nums.format.font.underline = "Single"; nums.format.horizontalAlignment = "Right";
            for (const r of b.rows) {
                if (r.indent) sheet.getRange(`A${r.row}`).format.indentLevel = r.indent;
                if (r.top) sheet.getRange(`A${r.row}:${end}${r.row}`).format.font.bold = true;
            }
        }
        sheet.getRange(`${last}:${last}`).columnHidden = true;
        sheet.freezePanes.freezeColumns(1);
    };

    // Changes to the workbook. Excel's own messages mean nothing to a user; which call it refused goes to the console.
    const edit = async (work) => {
        try { await busy(() => Excel.run(work)); } catch (e) {
            console.error("[As Reported] Excel refused:", e.message, JSON.stringify(e.debugInfo || {}));
            throw new Error("Excel couldn't update the As Reported sheet, so the download was stopped. If you are typing in a cell or the sheet is protected, finish or unprotect it and try again.");
        }
    };

    // The As Reported part of "Download Data". Nothing in the workbook is touched until the data has arrived; an error is
    // thrown to the caller so that the other sheets don't move to a new company on their own. False: the company has no such data.
    const download = async (fincode, name) => {
        if (!check.checked) return true;
        let data;
        try { data = await loadData(fincode); } catch (e) {
            console.warn("[As Reported] download:", e.message);
            throw new Error("Couldn't download the As Reported data, so nothing was changed. Try again, or untick As Reported.");
        }
        const plan = data && layOut(data, name);
        if (!plan) return false;
        const meta = { fincode: String(fincode), name, labels: {}, sheets: [SHEET], at: new Date().toISOString() };
        (data.filings || []).forEach((f) => { meta.labels[`${f.year}_${f.doc_type}`] = f.label; });
        await edit(async (context) => {
            const have = await clearSheet(context);
            // The record goes first: if writing stops half way, a click never opens the previous company's PDF.
            await writeStore(context, meta, plan.sources);
            writeSheet(have || context.workbook.worksheets.add(SHEET), plan, meta);
            await context.sync();
        });
        panel.close();
        bar.hidden = true;
        await learnSheets();
        const main = plan.blocks[0].mainPages.filter(Boolean).pop(); // the newest column's page, ready before the first click
        if (main) { const [year, type, page] = main.split("|"); loadPage({ fincode, year, type, page }).catch(() => {}); }
        return true;
    };

    // ── Clicks ──
    let ours = null; // id of the As Reported sheet in this workbook
    const learnSheets = () => Excel.run(async (context) => {
        const s = context.workbook.worksheets.getItemOrNullObject(SHEET);
        s.load("id");
        await context.sync();
        ours = s.isNullObject ? null : s.id;
    });

    const readStore = async (context, stamp) => {
        const used = context.workbook.worksheets.getItem(STORE).getUsedRange();
        used.load("values");
        await context.sync();
        const map = new Map(used.values.slice(1).map((r) => [`${r[0]}|${r[1]}`, r]));
        store = { stamp, meta: JSON.parse(stamp), map };
    };

    let turn = 0;
    const onSelect = async (args) => {
        if (!ours || args.worksheetId !== ours || !/^\$?[A-Z]+\$?\d+$/.test(args.address || "")) return; // one cell, on our sheet
        const addin = el("addinUI");
        if (addin && getComputedStyle(addin).display === "none") return; // not signed in
        const my = ++turn;
        try {
            const cite = await Excel.run(async (context) => {
                const sheet = context.workbook.worksheets.getItem(args.worksheetId), cell = sheet.getRange(args.address), used = sheet.getUsedRange();
                const row = cell.getEntireRow().getIntersectionOrNullObject(used), col = cell.getEntireColumn().getIntersectionOrNullObject(used);
                const record = context.workbook.worksheets.getItemOrNullObject(STORE).getRange("A1");
                cell.load("values,rowIndex,columnIndex"); row.load("values,columnIndex"); col.load("values,rowIndex"); record.load("values");
                await context.sync();
                if (row.isNullObject || col.isNullObject || record.isNullObject) return null;
                const id = row.values[0].find((v) => ROW_ID.test(v)), stamp = record.values[0][0];
                if (!id || !stamp) return null;
                if (store?.stamp !== stamp) await readStore(context, stamp);
                // the nearest header above the cell that names a period this row has
                const byLabel = new Map([...store.map.values()].filter((r) => r[0] === id).map((r) => [periodLabel(r[1]), r]));
                let source = null, head = null;
                for (let i = cell.rowIndex - col.rowIndex; i >= 0; i--) {
                    const v = String(col.values[i][0]);
                    if (/^((H1|H2|9M|FY|\w+) )?[A-Z][a-z]{2} 20\d\d$/.test(v)) { source = byLabel.get(v); head = col.rowIndex + i; break; }
                }
                if (!source) return null;
                // Beside a table with fewer columns, the nearest header is the one of a table further up: not a source.
                const headRow = sheet.getRange(`${head + 1}:${head + 1}`).getIntersectionOrNullObject(used);
                headRow.load("values");
                await context.sync();
                if (!headRow.values[0].includes(id.replace(/\d+$/, "header"))) return null;
                const [, period, value, year, type, page] = source, at = -row.columnIndex;
                return { fincode: store.meta.fincode, year, type, page, id: `${id}|${period}`, value, period: periodLabel(period), line: String(row.values[0][at] ?? "").trim(),
                    source: store.meta.labels[`${year}_${type}`] || year, changed: wasChanged(cell.values[0][0], value) };
            });
            if (!cite || my !== turn) return;
            cite.what = [cite.source, cite.line, cite.period, cite.value].filter(Boolean).join("  ·  ");
            // In a chat or a table being built, offer the source instead of covering the work.
            if (panel.root.hidden && ["datagpt", "downloadtable"].includes(document.body.dataset.view)) {
                bar.firstChild.textContent = `${cite.line}, ${cite.period}`;
                bar.cite = cite;
                bar.hidden = false;
            } else {
                bar.hidden = true;
                await panel.show(cite);
                follow(cite);
            }
        } catch (e) { console.warn("[As Reported] source:", e.message); }
    };

    // ── The whole PDF in its own window ──
    let win = null; // { send(cite) }
    const parts = (c) => ({ f: String(c.fincode), y: String(c.year), t: c.type, p: String(c.page), b: c.box ? c.box.join(",") : "", w: c.what });
    const follow = (cite) => { try { win?.send(parts(cite)); } catch (e) { win = null; } };
    const openPdf = (cite) => {
        if (win) return follow(cite);
        const page = new URL("source-pdf.html", location.href).href.split("?")[0];
        const inTab = () => {
            const w = window.open(viewerUrl(cite, page), "goia-source-pdf");
            if (!w) return warn("Couldn't open the PDF window. Allow pop-ups for this add-in and try again.");
            win = { send: (c) => { if (w.closed) win = null; else w.postMessage({ goiaSource: c }, location.origin); } };
        };
        // Excel on the web would draw the dialog over the sheet, so it gets a browser tab.
        if (Office.context.platform === Office.PlatformType?.OfficeOnline || !Office.context.ui?.displayDialogAsync) return inTab();
        Office.context.ui.displayDialogAsync(`${viewerUrl(cite, page)}&d=1`, { height: 90, width: 55 }, (res) => {
            if (res.status !== Office.AsyncResultStatus.Succeeded) return inTab(); // e.g. the table builder's window is open
            const d = res.value;
            win = { send: (c) => d.messageChild?.(JSON.stringify({ goiaSource: c })) };
            d.addEventHandler(Office.EventType.DialogEventReceived, () => { win = null; });
        });
    };

    const style = make("style", "", CSS);
    const panel = new SourcePanel({ loadPage, onOpenPdf: openPdf });
    const bar = make("div"); bar.id = "arBar"; bar.hidden = true; bar.setAttribute("role", "status");
    bar.append(make("span"), button("View source", "Show the PDF page this number came from", "ar-main", () => { bar.hidden = true; panel.show(bar.cite).then(() => follow(bar.cite)); }), button("×", "Close", "ar-close", () => { bar.hidden = true; }));
    document.head.append(style);
    document.body.append(panel.root, bar);

    Excel.run(async (context) => {
        context.workbook.worksheets.onSelectionChanged.add(onSelect);
        await context.sync();
    }).then(learnSheets).catch((e) => console.warn("[As Reported] clicks are off:", e.message));

    // after download-cleanup.js deleted the sheet
    const forget = () => { filled = []; store = ours = null; panel.close(); bar.hidden = true; };

    return { replaceText, download, forget, record: STORE, isTicked: () => check.checked, sheets: () => filled };
}
