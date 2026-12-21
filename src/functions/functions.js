/* global CustomFunctions, console */

// ── Custom Functions ──
// PING/WHOAMI/RECALCPROBE/GETTABLE below are leftover Phase 0 spike probes (identity
// propagation, recalculation behavior, dynamic arrays) and are harmless to leave in place.
// GET() is the real thing: =GIA.GET(company, metric, period) — a user should be able to type
// this by hand with just those 3 values, without knowing which real table/column a metric
// lives on. So resolution (metric name -> table/column, annual vs. quarterly, the period's
// literal stored value) happens HERE, inside the function itself, the one time it's actually
// needed — not pre-baked by a picker UI. `table`/`column`/`periodLiteral` exist only as
// optional power-user overrides (e.g. for a picker UI that already knows the answer and wants
// to skip the lookup, or to resolve a genuinely ambiguous metric by hand) — see resolveGetArgs.
//
// Imports METRIC_REGISTRY directly (the same JSON src/taskpane/taskpane.js's own Table Builder
// reads) but does NOT import any of taskpane.js's own JS — different webpack entry/bundle, and
// its resolution machinery (buildMetricRegistry/resolveStandardMetric/loadPeriodJoinMetadata)
// lives nested inside applyRibbonView's own view-specific closures anyway, not in a scope this
// file could reach even if it tried. This resolver is a smaller, self-contained parallel: it
// trusts METRIC_REGISTRY's own "prefer" table directly rather than cross-checking ties across
// the ENTIRE live catalog the way the regular Table Builder does, but still fetches and parses
// that table's real schema doc before ever building SQL, so a stale/wrong registry candidate
// surfaces as a clear GET_ERROR instead of a silently wrong query.
import METRIC_REGISTRY from "../taskpane/metric-registry.json";

/**
 * SPIKE ONLY. Proves the Custom Functions manifest/webpack wiring works at all — no network,
 * no async, nothing that could fail for any reason other than "the plumbing is broken."
 * @customfunction
 * @helpUrl https://goindia-addin.netlify.app/help.html#diagnostic
 * @returns {string} A static string.
 */
function ping() {
    return "pong";
}

/**
 * SPIKE ONLY. Reads the SAME localStorage key the task pane's own getWalletIdentity() reads
 * (see taskpane.js:1079) to prove — or disprove — that this runtime shares the task pane's
 * identity. Log into the add-in via the task pane FIRST, then type this formula in the same
 * Excel session.
 * @customfunction
 * @helpUrl https://goindia-addin.netlify.app/help.html#diagnostic
 * @returns {string} The logged-in user's id, or "NO_LOCAL_STORAGE_USER" if nothing is there.
 */
function whoami() {
    try {
        const raw = localStorage.getItem("user");
        if (!raw) return "NO_LOCAL_STORAGE_USER";
        const user = JSON.parse(raw);
        return user && user.UserId ? String(user.UserId) : "NO_LOCAL_STORAGE_USER";
    } catch (e) {
        return `WHOAMI_ERROR: ${e.message}`;
    }
}

/**
 * SPIKE ONLY. No network call — a free probe for how often Excel actually re-invokes a plain
 * async custom function. Put it in a cell, then: save+reopen the workbook, edit an unrelated
 * cell elsewhere on the sheet, press F9/Ctrl+Alt+F9, and edit `nonce` itself — note which of
 * these actually change the returned timestamp.
 * @customfunction
 * @helpUrl https://goindia-addin.netlify.app/help.html#diagnostic
 * @param {number} nonce Any value — changing it is the "edited input" trigger specifically.
 * @returns {Promise<string>} The ISO timestamp of this invocation.
 */
async function recalcProbe(nonce) {
    return new Date().toISOString();
}

// Same bearer-token convention as gapiHeaders() in taskpane.js (taskpane.js:937-941) — a static,
// build-time-baked value via the SAME webpack.DefinePlugin injection, identical regardless of
// which bundle/runtime reads it.
const GOINDIASTOCKS_API_TOKEN = process.env.GOINDIASTOCKS_API_TOKEN || "";

// Shown the instant a GET()/ENTITY() cell starts resolving, in place of Excel's own default
// #BUSY! placeholder — see get()/entityGet() below, both now "streaming" custom functions
// (CustomFunctions.StreamingInvocation) specifically so they can set this before the real
// value is ready, which a plain Promise-returning function can never do: Excel shows #BUSY!
// for ANY pending async custom function, hard-coded, with no way for the function itself to
// override that text.
const FETCHING_PLACEHOLDER = "#FETCHING";

// GIA.ENTITY()'s own equivalent of GET()'s "Data not available" (see getInner's own comment
// on that exact string) — the entity/metric/period combination is a real, valid thing to ask
// for, it just has no value on record (a metric that was never scraped for this specific
// company, an F&O contract-day with no trade, etc.). Every runEntitySteps() "no match at
// step" case below returns this, with plain:true so entityGetInner doesn't wrap it in the
// GET_ERROR: prefix that's reserved for actual usage/developer mistakes (bad entity type,
// missing argument, a registry authoring error) rather than an ordinary data gap.
const ENTITY_NO_MATCH_MESSAGE = "Fetch Error: Data not available";

const BASIC_INFO_TABLE = "GIAStock_Data.dbo.basic_info";
// get()'s own table/column arguments are attacker-controllable text that ends up straight in raw
// SQL (see safeIdentifier + the allowlist check in get() below) — GIAStock_Data.dbo.* is allowed
// by pattern because every METRIC_REGISTRY table genuinely lives there, and GET() allows NOTHING
// outside that one database: it's deliberately scoped to financial metrics/companies only. A
// non-Company entity (Sector, PMS, MTF, Bulk/Block Deals, ...) — including one backed by a table
// outside GIAStock_Data, like bulk_block_record — goes through GIA.ENTITY() instead (see
// entity-registry.json/ENTITY_REGISTRY.md), never by widening this check.
const SCHEMA_BASE_URL = "https://ir-reports.s3.ap-south-1.amazonaws.com/dbcatalog/";
const PERIOD_FORMAT_PLAIN_YEAR = "PLAIN_YEAR";
const PERIOD_FORMAT_MONTH_YEAR_ANNUAL = "MONTH_YEAR_ANNUAL";
const PERIOD_FORMAT_MONTH_YEAR_QUARTERLY = "MONTH_YEAR_QUARTERLY";
// consensus_estimate's own period column (e.g. "FY2029") — annual-only, same as PLAIN_YEAR/
// MONTH_YEAR_ANNUAL above, just a different literal shape.
const PERIOD_FORMAT_FY_YEAR = "FY_YEAR";
// The forward fiscal-quarter mapping sc_quater_data's own doc documents: Jun/Sep/Dec belong to
// the NEXT fiscal year, Mar to the SAME one — same convention taskpane.js's own Table Builder
// uses, duplicated here since this file is deliberately self-contained (see the header comment).
const QUARTER_MONTH_BY_NO = { 1: "Jun", 2: "Sep", 3: "Dec", 4: "Mar" };

// Identifier-only charset — for table/column/periodColumn/modeColumn names when used as raw SQL
// identifiers.
const safeIdentifier = (s) => String(s || "").replace(/[^A-Za-z0-9_.]/g, "");
// Real column names carry spaces/parens/%/&/-/. (e.g. "EBITDA Margin (%)", "Net Debt to Equity").
const safeColumnName = (s) => String(s || "").replace(/[^a-zA-Z0-9 %()&/._-]/g, "");
const shortTableName = (t) => String(t || "").split(".").pop();

// Shared by GET()'s own value fetch and the templated-table column resolver below — same
// auth/body shape taskpane.js's own runGeneratedSql uses.
async function runWalletQueryRaw(sql, userQuery) {
    const res = await fetch("https://api.goindiastocks.com/wallet/excel_run_query", {
        method: "POST",
        headers: { "Authorization": `Bearer ${GOINDIASTOCKS_API_TOKEN}`, "Content-Type": "application/json" },
        body: JSON.stringify({
            user_id: null, enterprise_id: null,
            sql, user_query: userQuery, display_name: "GIA.GET",
            tables_used: [], title: null, description: null,
        }),
    });
    if (!res.ok) {
        let detail = "";
        try { detail = (await res.json()).detail || ""; } catch (e) { /* body wasn't JSON */ }
        throw new Error(detail || String(res.status));
    }
    return res.json();
}

// EVERY /wallet/excel_run_query call from this runtime goes through one chain, one at a time.
// This is not a politeness throttle — it's a correctness requirement. taskpane.js hit this twice
// and documented it both times (its loadCatalogEntries templated-column loop and its
// gatherAllMetricNames call, both deliberately sequential rather than Promise.all): firing several
// of these simultaneously makes SOME come back truncated/incomplete, silently losing rows. Excel
// invokes custom functions in PARALLEL, so a sheet full of GIA.GET was doing exactly that — which
// is why batching below matters twice over: serializing thousands of calls would be unusable,
// serializing the handful that batching leaves is not.
let walletQueryChain = Promise.resolve();
function runWalletQuery(sql, userQuery) {
    const result = walletQueryChain.then(() => runWalletQueryRaw(sql, userQuery));
    // The chain itself must never stay rejected, or one failure would poison every later call.
    walletQueryChain = result.then(() => {}, () => {});
    return result;
}

// The JSON-backed ("dynamic" metric_type) entities' counterpart to runWalletQueryRaw/
// runWalletQuery above — see the "json_path_value" step kind below, and the matching
// /excel_entity_json_lookup endpoint (backend/routers/wallet.py) for what moved server-side and
// why: the fetch-and-walk of a company's/contract's JSON file used to happen right here, once per
// cell, with no cache; now this just hands over a URL + a small traversal recipe and gets back
// the one value, with the server caching the fetched JSON across every caller for a few minutes.
// Serialized through its OWN chain, separate from walletQueryChain above — this never touches SQL
// Server/pyodbc at all (plain Python dict/list traversal + a requests.get to S3), so there's no
// reason to believe it shares the SQL endpoint's own documented concurrency issue, but there's
// also no live evidence it doesn't; running its own independent one-at-a-time queue costs little
// (every /excel_entity_json_lookup call that matters is one per GIA.ENTITY cell, same modest
// volume batching already keeps SQL calls to) and avoids learning the hard way that it does.
async function runEntityJsonLookupRaw(url, urlPrefix, path, values) {
    const res = await fetch("https://api.goindiastocks.com/wallet/excel_entity_json_lookup", {
        method: "POST",
        headers: { "Authorization": `Bearer ${GOINDIASTOCKS_API_TOKEN}`, "Content-Type": "application/json" },
        body: JSON.stringify({ url, url_prefix: urlPrefix || null, path, values }),
    });
    if (!res.ok) {
        let detail = "";
        try { detail = (await res.json()).detail || ""; } catch (e) { /* body wasn't JSON */ }
        throw new Error(detail || String(res.status));
    }
    return res.json(); // { value } or { error }
}

let entityJsonLookupChain = Promise.resolve();
function runEntityJsonLookup(url, urlPrefix, path, values) {
    const result = entityJsonLookupChain.then(() => runEntityJsonLookupRaw(url, urlPrefix, path, values));
    entityJsonLookupChain = result.then(() => {}, () => {});
    return result;
}

// A column name containing "<...>" is a TEMPLATE placeholder in the schema doc (e.g.
// "<filter_name where Type='Y'> (e.g. Revenue, ROAE)" for sc_year_data) rather than a real
// column — these tables register their real per-metric columns dynamically, so the doc lists
// one placeholder row instead of all ~168 of them. Confirmed live: sc_year_data's own doc text
// says exactly this ("Column names in this table correspond exactly to 'filter_name' values in
// 'GIAStock_Data.dbo.global_filter'...").
const isTemplatedColumnName = (name) => /<[^>]+>/.test(name);
// Resolves a templated table's REAL column names straight from INFORMATION_SCHEMA — same
// mechanism taskpane.js's own resolveTemplatedTableColumns uses for the regular Table Builder,
// since different templated tables relate to global_filter differently (1:1 by filter_name for
// some, 1:many for others per taskpane.js's own comment) and INFORMATION_SCHEMA is the one
// source that's correct regardless of which convention a given table follows. Paginated on
// ORDINAL_POSITION since /wallet/excel_run_query row-caps every call (sc_year_data alone has
// ~168 real columns). Cached for this runtime's lifetime — every GIA.GET formula referencing the
// same templated table reuses one resolution.
// Caches the in-flight PROMISE, not the resolved value: the value was only ever stored after its
// own await, so a burst of cells (Excel invokes custom functions in parallel) could all miss the
// cache and fire the same lookup several times over before the first one came back. Storing the
// promise means every later caller joins the one already running.
const realColumnsCache = new Map();
function fetchRealTableColumns(qualifiedTable) {
    if (!realColumnsCache.has(qualifiedTable)) realColumnsCache.set(qualifiedTable, fetchRealTableColumnsUncached(qualifiedTable));
    return realColumnsCache.get(qualifiedTable);
}
async function fetchRealTableColumnsUncached(qualifiedTable) {
    const parts = qualifiedTable.split(".");
    let names = [];
    if (parts.length === 3 && parts.every((p) => /^[A-Za-z0-9_]+$/.test(p))) {
        const [dbName, schemaName, tblName] = parts;
        let cursor = 0;
        try {
            for (let guard = 0; guard < 50; guard++) {
                const sql = `SELECT COLUMN_NAME, ORDINAL_POSITION FROM ${dbName}.INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = '${schemaName}' AND TABLE_NAME = '${tblName}' AND ORDINAL_POSITION > ${cursor} ORDER BY ORDINAL_POSITION`;
                const data = await runWalletQuery(sql, "[GIA.GET] column lookup");
                const batch = data.rows || [];
                if (!batch.length) break;
                names.push(...batch.map((r) => r[0]));
                cursor = batch[batch.length - 1][1];
                if (!data.truncated) break;
            }
        } catch (e) { /* leave names as whatever was collected before the failure */ }
    }
    return names;
}
// A BARE/short name (no dot — only ever METRIC_REGISTRY's own slot.prefer, or a short name typed
// directly into a formula) is assumed to live in GIAStock_Data, which is true for every registry
// table but NOT a safe assumption in general. An ALREADY-QUALIFIED name (one a caller explicitly
// passed as a table/column override) is returned verbatim instead of being reconstructed —
// reconstructing it from scratch is exactly the bug this replaces: resolveGetArgs used to reduce
// a caller's already-qualified table down to its bare name (shortTableName) and hand THAT to
// this function, which then silently rebuilt the WRONG database for any table that wasn't
// actually in GIAStock_Data, 403ing its schema fetch with no indication why. get() itself still
// only ever ACCEPTS the result if it resolves to GIAStock_Data.dbo.* (see its own isDefaultDatabaseTable
// check) — this function just qualifies correctly either way, before that check runs.
const qualifyTable = (nameOrShort) => {
    const value = String(nameOrShort || "");
    if (value.includes(".")) return value;
    return value === "basic_info" ? BASIC_INFO_TABLE : `GIAStock_Data.dbo.${value}`;
};

// Converts a 2-digit fiscal-year suffix (as buildFormulaGrid's own "FY26"/"Q3 FY26" labels in
// taskpane.js carry — see parseFiscalLabel below) to a full 4-digit year, by picking whichever
// century keeps it within 10 years of the current year. This warehouse's annual data runs from
// 1991 to a handful of forward estimate years, so a flat "assume 2000s" guess would silently
// misread a genuine "FY91" (1991) as 2091 instead.
function fiscalTwoDigitToFullYear(twoDigit) {
    const now = new Date().getFullYear();
    const candidate2000s = 2000 + twoDigit;
    return candidate2000s > now + 10 ? 1900 + twoDigit : candidate2000s;
}
// Parses the EXACT label text buildFormulaGrid writes into a table's own Period column —
// "FY26"/"FY2026" (annual) or "Q3 FY26"/"Q3 FY2026" (quarterly) — so a formula can reference that
// CELL directly instead of baking its year/quarter in as separate literal arguments; editing the
// cell then re-targets the period on the next recalculation, the same live-reference property the
// company argument already has when it's a cell reference too (see buildFormulaGrid's own comment
// in taskpane.js). Returns null for anything else, INCLUDING a plain number — a hand-typed
// `=GIA.GET(company,metric,2026)` never reaches this at all (Excel passes that as a JS number, not
// a string), so the existing numeric path in get() below is completely unaffected either way.
function parseFiscalLabel(period) {
    if (typeof period !== "string") return null;
    const m = period.trim().match(/^(?:Q([1-4])\s+)?FY(\d{2}|\d{4})$/i);
    if (!m) return null;
    const quarterNo = m[1] ? parseInt(m[1], 10) : null;
    const yearDigits = m[2];
    const fiscalYear = yearDigits.length === 2 ? fiscalTwoDigitToFullYear(parseInt(yearDigits, 10)) : parseInt(yearDigits, 10);
    return { fiscalYear, quarterNo };
}
const classifyPeriodFormat = (example, dataFrequency) => {
    const ex = String(example || "").trim();
    if (/^\d{4}$/.test(ex)) return { format: PERIOD_FORMAT_PLAIN_YEAR };
    if (/^FY\d{4}$/i.test(ex)) return { format: PERIOD_FORMAT_FY_YEAR };
    const monthYear = ex.match(/^([A-Za-z]{3})(\d{4})$/);
    if (monthYear) {
        const freq = String(dataFrequency || "").toLowerCase();
        if (freq.startsWith("year")) return { format: PERIOD_FORMAT_MONTH_YEAR_ANNUAL, monthPrefix: monthYear[1] };
        if (freq.startsWith("quarter")) return { format: PERIOD_FORMAT_MONTH_YEAR_QUARTERLY };
    }
    return null;
};
const literalPeriodValue = (periodInfo, requested) => {
    if (periodInfo.format === PERIOD_FORMAT_PLAIN_YEAR) return requested.quarterNo ? null : String(requested.fiscalYear);
    if (periodInfo.format === PERIOD_FORMAT_FY_YEAR) return requested.quarterNo ? null : `FY${requested.fiscalYear}`;
    if (periodInfo.format === PERIOD_FORMAT_MONTH_YEAR_ANNUAL) {
        return requested.quarterNo ? null : `${periodInfo.monthPrefix}${requested.fiscalYear}`;
    }
    if (!requested.quarterNo) return null; // MONTH_YEAR_QUARTERLY needs an actual quarter
    const month = QUARTER_MONTH_BY_NO[requested.quarterNo];
    const calendarYear = requested.quarterNo === 4 ? requested.fiscalYear : requested.fiscalYear - 1;
    return `${month}${calendarYear}`;
};
// Parses a dbcatalog schema doc's Identifier+Data Columns tables into name -> { example } —
// covers BOTH sections since a metric's own column usually lives under Data Columns, while
// fincode/mode/year live under Identifier Columns.
const extractColumnDetails = (markdown) => {
    const details = new Map();
    let inSection = false, pastSeparator = false;
    for (const rawLine of markdown.split("\n")) {
        const line = rawLine.trim();
        if (/^###\s+(Identifier|Data)\s+Columns/i.test(line)) { inSection = true; pastSeparator = false; continue; }
        if (!inSection) continue;
        if (line.startsWith("#") || line === "---") { inSection = false; continue; }
        if (line === "") continue;
        if (!line.startsWith("|")) continue;
        if (/^\|[-\s|]+\|$/.test(line)) { pastSeparator = true; continue; }
        if (!pastSeparator) continue;
        const cells = line.split("|");
        const name = cells[1] ? cells[1].trim() : "";
        if (name) details.set(name, { example: cells[2] ? cells[2].trim() : "" });
    }
    return details;
};
const extractDataFrequency = (markdown) => {
    for (const rawLine of markdown.split("\n")) {
        const m = rawLine.match(/\|\s*\*\*Data Frequency\*\*\s*\|\s*([^|]+)\|/i);
        if (m) return m[1].trim();
    }
    return null;
};
// Scoped to this runtime's lifetime (the shared-runtime page, so it persists across every
// GIA.GET cell for the whole Excel session, not just one call) — every formula referencing the
// same table reuses one fetch instead of paying for it again.
// Caches the in-flight PROMISE rather than the resolved value, for the same reason
// realColumnsCache above does — see its own comment.
const schemaCache = new Map();
// Takes the FULLY-QUALIFIED table name directly now — callers already have it (either from
// qualifyTable, or straight from a caller-supplied override), so this no longer re-derives it
// itself. Re-deriving it from a bare short name here (the previous shape) is exactly what caused
// GET() to silently rebuild the WRONG database for a table outside GIAStock_Data — see qualifyTable's
// own comment. Cache key is now the qualified name too, which is fine: it's still one cache entry
// per real table, just addressed by its full name instead of its short one.
const loadTableSchema = (qualified) => {
    if (!schemaCache.has(qualified)) {
        const pending = loadTableSchemaUncached(qualified);
        // A REJECTED promise must not stay cached the way a resolved one does — otherwise a single
        // transient S3 blip would permanently break every formula on that table for the rest of
        // the session. (Caching the value only after the await, as this used to, got that right by
        // accident; caching the promise has to do it on purpose.)
        pending.catch(() => schemaCache.delete(qualified));
        schemaCache.set(qualified, pending);
    }
    return schemaCache.get(qualified);
};
const loadTableSchemaUncached = async (qualified) => {
    // dbcatalog's .md filenames are keyed by the FULLY-QUALIFIED table name (confirmed against
    // index.json, e.g. "GIAStock_Data.dbo.sc_year_data.md"), not the short name METRIC_REGISTRY's
    // "prefer"/table overrides use — fetching the short name 403s (S3 hides "no such key" behind
    // a 403 for anonymous requests, rather than a 404).
    const res = await fetch(`${SCHEMA_BASE_URL}${encodeURIComponent(qualified)}.md`);
    if (!res.ok) throw new Error(`schema fetch for "${qualified}" returned ${res.status}`);
    const markdown = await res.text();
    return { details: extractColumnDetails(markdown), frequency: extractDataFrequency(markdown) };
};

/**
 * The single resolution point GET() calls on every invocation: given whatever the caller
 * supplied (a metric name and/or explicit table/column/periodLiteral overrides), returns the
 * fully-resolved `{ table, column, periodColumn, periodLiteral, modeColumn }` GET() needs to
 * build its query, or `{ error }`. Three override params let a caller skip part or all of this:
 * - `table` + `column` + `periodLiteral` ALL given: skips every lookup entirely (no network
 *   call) — the caller is fully responsible for correctness in this case, including mode and
 *   quarter (if any) are baked into `periodLiteral` directly, so `quarterNo` is ignored here.
 * - `table` + `column` given, `periodLiteral` missing: skips the metric->table lookup, but
 *   still fetches that table's schema to find its period column/format + mode column.
 * - Neither given: looks the metric up in METRIC_REGISTRY — the quarterly slot when `quarterNo`
 *   is given (falling back to annual if the metric has no quarterly form), otherwise the annual
 *   slot (falling back to quarterly) — then fetches that table's schema the same way.
 */
// The per-table resolution body resolveGetArgs runs for its primary (annual/quarterly) slot —
// factored out so the same logic can also resolve a metric's consensus-estimate fallback slot
// below, against a different table/column but the same period/quarterNo.
async function resolveTableColumnArgs(short, candidateColumns, period, quarterNo, tableOverride, periodLiteral) {
    // The caller's OWN table argument (when given) is what must be qualified, not `short` — by
    // this point `short` has already been reduced to the bare name (shortTableName above), which
    // throws away a caller-supplied qualifier. table is only ever ABSENT when short instead came
    // from METRIC_REGISTRY's own slot.prefer (always a bare name genuinely in GIAStock_Data), so
    // qualifyTable's short-name fallback is still exactly right for that case.
    const qualified = qualifyTable(tableOverride || short);
    let schema;
    try { schema = await loadTableSchema(qualified); } catch (e) { return { error: `couldn't load "${qualified}"'s schema: ${e.message}` }; }

    if (short === "basic_info") {
        const col = candidateColumns.find((c) => schema.details.has(c));
        if (!col) return { error: `couldn't match a real column on basic_info` };
        return { table: BASIC_INFO_TABLE, column: col, periodColumn: "", periodLiteral: "", modeColumn: "", estimateColumn: "" };
    }

    let cols = candidateColumns.filter((c) => schema.details.has(c));
    if (!cols.length && Array.from(schema.details.keys()).some(isTemplatedColumnName)) {
        // Templated table (e.g. sc_year_data, sc_quater_data) — its real per-metric columns
        // never appear literally in the doc, so fall back to INFORMATION_SCHEMA.
        const realColumns = await fetchRealTableColumns(qualified);
        cols = candidateColumns.filter((c) => realColumns.includes(c));
    }
    if (!cols.length) return { error: `couldn't match a real column on ${short}` };
    const names = Array.from(schema.details.keys());
    if (!names.some((n) => n.toLowerCase() === "fincode")) return { error: `${short} has no fincode column to join on` };
    const modeColumn = names.find((n) => n.toLowerCase() === "mode") || "";
    // Some tables (e.g. sc_cagr_data) store both actual historical values AND future consensus
    // estimates under the same period key, flagged by this column — mirrors taskpane.js's own
    // loadPeriodJoinMetadata/buildDeterministicQuery estimateFilter, so GET() can't silently
    // return a forecast instead of the real actual for a period both exist for. A dedicated
    // estimates table (consensus_estimate) carries no such flag — every row there already IS an
    // estimate, so there's nothing to exclude.
    const estimateColumn = names.find((n) => n.toLowerCase() === "estimate") || "";
    // Most tables key a period by a "year" column; consensus_estimate instead has "period"
    // (its own example value "FY2029" — PERIOD_FORMAT_FY_YEAR above).
    const periodColName = names.find((n) => n.toLowerCase() === "year") || names.find((n) => n.toLowerCase() === "period");

    let resolvedPeriodLiteral = periodLiteral || "";
    let periodColumn = "";
    if (periodColName) {
        periodColumn = periodColName;
        if (!resolvedPeriodLiteral) {
            const periodInfo = classifyPeriodFormat(schema.details.get(periodColName).example, schema.frequency);
            if (!periodInfo) return { error: `${short}'s period format wasn't recognized` };
            const fiscalYear = parseInt(period, 10);
            if (!Number.isFinite(fiscalYear)) return { error: "a numeric fiscal year is required" };
            const literal = literalPeriodValue(periodInfo, { fiscalYear, quarterNo: quarterNo || null });
            if (literal === null) {
                return { error: quarterNo ? `${short} doesn't have quarterly data for this metric` : "this metric only reports quarterly — a quarter (1-4) is required" };
            }
            resolvedPeriodLiteral = literal;
        }
    } else if (quarterNo) {
        return { error: `${short} has no period column to filter a quarter on` };
    }
    return { table: qualified, column: cols.join("|"), periodColumn, periodLiteral: resolvedPeriodLiteral, modeColumn, estimateColumn };
}

async function resolveGetArgs(metric, period, quarterNo, table, column, periodLiteral) {
    if (table && column && periodLiteral) {
        return { table: qualifyTable(table), column, periodColumn: "", periodLiteral, modeColumn: "", estimateColumn: "" };
    }

    let short = table ? shortTableName(table) : null;
    let candidateColumns = column ? String(column).split("|") : null;
    let registryEntry = null;

    if (!short || !candidateColumns) {
        if (!metric) return { error: "metric is required when table/column aren't both given" };
        registryEntry = (METRIC_REGISTRY.metrics || []).find((m) => m.name === metric);
        if (!registryEntry) return { error: `"${metric}" isn't a known metric` };
        const slot = quarterNo ? (registryEntry.quarterly || registryEntry.annual) : (registryEntry.annual || registryEntry.quarterly);
        if (!slot || !slot.prefer) return { error: `"${metric}" has no resolvable table` };
        short = short || slot.prefer;
        candidateColumns = candidateColumns || slot.columns || [];
    }

    const resolved = await resolveTableColumnArgs(short, candidateColumns, period, quarterNo, table, periodLiteral);
    if (resolved.error) return resolved;

    // "estimates if otherwise": an ANNUAL request (never quarterly — consensus_estimate has no
    // quarterly grain) for a metric the registry gives a dedicated estimate column mirrors
    // taskpane.js's own Table Builder (resolveStandardMetric's `future && !quarterly && entry.estimate`
    // branch) — tried by getInner only once the primary actuals table comes back with no row for
    // this period, never as a substitute for an actual that genuinely exists.
    if (!quarterNo && registryEntry && registryEntry.estimate) {
        const fallback = await resolveTableColumnArgs("consensus_estimate", [registryEntry.estimate], period, quarterNo, null, null);
        if (!fallback.error) resolved.fallback = fallback;
    }
    return resolved;
}

// ── Batching ──────────────────────────────────────────────────────────────────────────────────
// GET() used to build a one-row "SELECT TOP 1 ..." and fetch it per cell, which made the number of
// network calls a function of the number of CELLS. A 50-company x 10-metric x 5-year table is 2,500
// cells, i.e. 2,500 round trips; the whole cost is network, not Excel's own calculation engine.
// Everything below turns that into a function of the number of distinct TABLES instead: requests
// arriving in the same recalculation burst are collected, companies are resolved once, and each
// table is read with a single multi-company/multi-period/multi-column query.
//
// Every tunable lives here because the backend's own metering behavior isn't known — these are the
// knobs that trade call count against latency.
const BATCH_WINDOW_MS = 20;        // Excel fires a recalculation's cells in one burst; this collects it
const MAX_BATCH_REQUESTS = 2000;   // flush early rather than let one flush grow unboundedly
const MAX_NAMES_PER_RESOLVE = 40;  // UNION ALL branches per company-resolution query
const MAX_MATCHES_PER_NAME = 10;   // candidate basic_info rows kept per name (see resolveCompanies)
const VALUE_CACHE_TTL_MS = 6 * 60 * 60 * 1000;
// Company financials are effectively immutable once reported, so a value is reused for the session;
// the TTL above only self-heals a session left open for days across a results announcement.
// /wallet/excel_run_query wraps every query in a row cap and reports it back as `limit` (observed:
// 5,000). This starts under that and re-tunes itself from the first real response, so the figure
// here never has to be exactly right.
let rowBudget = 4000;

const escapeSqlLiteral = (s) => String(s).replace(/'/g, "''");
const valueCache = new Map();    // "table|column|company|periodLiteral" -> { value, found, fetchedAt }
const companyCache = new Map();  // raw company argument -> [{ fincode, compName }, ...] (empty = no match)
let pendingRequests = [];
let flushTimer = null;

// Keyed on the company STRING the formula actually passed, not on a resolved fincode: which
// fincode wins isn't known until the rows come back (see the candidate walk in flushBatch).
const valueCacheKey = (r) => `${r.table}|${r.column}|${r.company}|${r.periodLiteral}`;

// Resolves each DISTINCT company string to its matching basic_info rows, once per session.
//
// Deliberately a UNION ALL of per-name LIKE branches rather than one OR-ed LIKE, so each name is
// matched exactly as the old per-cell query matched it and batching can't change what a given
// string resolves to. (Verified against the live backend: this shape survives the server's own
// "SELECT TOP N * FROM (<sql>) AS t" wrapper, which is also why it can't be written as a CTE.)
//
// Each branch keeps up to MAX_MATCHES_PER_NAME rows IN NATURAL ORDER rather than just TOP 1,
// because the old query applied its TOP 1 AFTER joining to the data table — so a name matching
// both an entity with no rows and one with rows (e.g. a "- DVR Ordinary" listing alongside the
// main one) resolved to the one that actually had data. Row 0 is still what a bare TOP 1 would
// have returned, so the common unambiguous case is unchanged; the rest are fallbacks that only
// come into play when an earlier candidate has no row for the period being asked for.
async function resolveCompanies(names) {
    const todo = names.filter((n) => !companyCache.has(n));
    for (let i = 0; i < todo.length; i += MAX_NAMES_PER_RESOLVE) {
        const chunk = todo.slice(i, i + MAX_NAMES_PER_RESOLVE);
        const sql = chunk.map((name) => {
            const safe = escapeSqlLiteral(name);
            return `SELECT TOP ${MAX_MATCHES_PER_NAME} '${safe}' AS q, b.fincode, b.CompName FROM ${BASIC_INFO_TABLE} b `
                + `WHERE b.CompName LIKE '%${safe}%' AND b.isdefault = 'yes'`;
        }).join("\nUNION ALL\n");
        const data = await runWalletQuery(sql, `[GIA.GET] resolve ${chunk.length} compan${chunk.length === 1 ? "y" : "ies"}`);
        const hits = new Map();
        for (const row of (data.rows || [])) {
            const q = String(row[0]);
            if (!hits.has(q)) hits.set(q, []);
            hits.get(q).push({ fincode: String(row[1]), compName: row[2] });
        }
        // A name with no rows genuinely matched nothing — cached as an empty list so it isn't
        // re-asked on every later recalculation.
        for (const name of chunk) companyCache.set(name, hits.get(name) || []);
    }
}

// One query per table: every fincode x every period x every column that table's pending requests
// asked for. Mirrors the SQL shape buildDeterministicQuery already runs in production
// (taskpane.js), minus the ranking/multi-table-join machinery GET() has no use for.
function buildBatchSql(group, fincodes) {
    const periodColumn = safeIdentifier(group.periodColumn);
    const modeColumn = safeIdentifier(group.modeColumn);
    const estimateColumn = safeIdentifier(group.estimateColumn);
    const inList = fincodes.map((f) => `'${escapeSqlLiteral(f)}'`).join(", ");
    const isBasicInfo = group.table === BASIC_INFO_TABLE;
    const alias = isBasicInfo ? "b" : "t1";

    const select = ["b.fincode"];
    if (!isBasicInfo && periodColumn) select.push(`${alias}.[${periodColumn}] AS [Period]`);
    // One output column per DISTINCT real column the group needs — a request whose metric resolved
    // to an "A|B" candidate list picks the first non-null of its own candidates from the row, which
    // is what the old per-cell COALESCE(...) did, just done once for every request that shares them.
    for (const c of group.columns) select.push(`${alias}.[${c}] AS [${c}]`);

    let sql = `SELECT ${select.join(", ")} FROM ${BASIC_INFO_TABLE} b`;
    if (!isBasicInfo) {
        sql += ` JOIN ${group.table} t1 ON t1.fincode = b.fincode`;
        // mode (Consolidated vs Standalone) is never a literal — it comes from basic_info's own
        // column, and only tables that actually have one get the join.
        if (modeColumn) sql += ` AND t1.[${modeColumn}] = b.mode`;
    }
    sql += ` WHERE b.fincode IN (${inList}) AND b.isdefault = 'yes'`;
    if (!isBasicInfo && periodColumn && group.periods.length) {
        sql += ` AND ${alias}.[${periodColumn}] IN (${group.periods.map((p) => `'${escapeSqlLiteral(p)}'`).join(", ")})`;
    }
    // Never let a future consensus-estimate row win over the real actual for the same period —
    // see the estimateColumn comment in resolveGetArgs.
    if (!isBasicInfo && estimateColumn) sql += ` AND ${alias}.[${estimateColumn}] = 'no'`;
    return sql;
}

// Runs one table-group over one set of fincodes and hands each row back keyed by (fincode, period).
// A response that still comes back `truncated` is split and re-run rather than trusted: the repo's
// standing rule for this endpoint (three separate implementations of it) is that a short read must
// never be mistaken for a complete one.
async function fetchGroupChunk(group, fincodes, depth = 0) {
    const sql = buildBatchSql(group, fincodes);
    const data = await runWalletQuery(sql, `[GIA.GET] ${shortTableName(group.table)} x${fincodes.length}`);
    if (Number.isFinite(data.limit) && data.limit > 0) rowBudget = Math.min(rowBudget, data.limit - 1);
    if (data.truncated && fincodes.length > 1 && depth < 6) {
        const mid = Math.ceil(fincodes.length / 2);
        const [a, b] = await Promise.all([
            fetchGroupChunk(group, fincodes.slice(0, mid), depth + 1),
            fetchGroupChunk(group, fincodes.slice(mid), depth + 1),
        ]);
        for (const [k, v] of b) a.set(k, v);
        return a;
    }
    const columns = (data.columns || []).map((c) => c.name);
    const fincodeIdx = 0; // selected first, by construction
    const periodIdx = columns.indexOf("Period");
    const byKey = new Map();
    for (const row of (data.rows || [])) {
        const period = periodIdx >= 0 ? String(row[periodIdx]) : "";
        byKey.set(`${String(row[fincodeIdx])}|${period}`, { row, columns });
    }
    return byKey;
}

// ── Snapshot-metric fallback ────────────────────────────────────────────────────────────────
// Some tables hold exactly one row per company that gets OVERWRITTEN on every re-scrape rather
// than accumulating a new row per period — e.g. a "latest" figure whose own period column just
// advances to today's date each time it refreshes. A formula built against yesterday's period
// literal then finds nothing in fetchGroupChunk's own period-filtered query above — not because
// the metric is missing, but because that exact row doesn't exist under that period any more.
//
// Telling that apart from a GENUINE miss (this company never had this period at all) needs one
// more query, run only for requests that already missed above: fetch each missed fincode's own
// row(s) in this table with NO period filter at all, capped at 2 per fincode via ROW_NUMBER() —
// enough to tell "exactly one row exists" (a snapshot — use it regardless of which period it's
// actually dated) from "two or more exist" (genuinely multi-period — the requested one really
// isn't there) without ever pulling a table's full history just to answer that question.
function buildSnapshotProbeSql(group, fincodes) {
    const periodColumn = safeIdentifier(group.periodColumn);
    const modeColumn = safeIdentifier(group.modeColumn);
    const estimateColumn = safeIdentifier(group.estimateColumn);
    const inList = fincodes.map((f) => `'${escapeSqlLiteral(f)}'`).join(", ");
    const innerCols = group.columns.map((c) => `t1.[${c}] AS [${c}]`).join(", ");
    const outerCols = group.columns.map((c) => `[${c}]`).join(", ");
    let sql = `SELECT fincode, [Period], ${outerCols} FROM (`
        + `SELECT t1.fincode AS fincode, t1.[${periodColumn}] AS [Period], ${innerCols}, `
        + `ROW_NUMBER() OVER (PARTITION BY t1.fincode ORDER BY t1.[${periodColumn}] DESC) AS rn `
        + `FROM ${group.table} t1 JOIN ${BASIC_INFO_TABLE} b ON t1.fincode = b.fincode`;
    if (modeColumn) sql += ` AND t1.[${modeColumn}] = b.mode`;
    sql += ` WHERE b.fincode IN (${inList}) AND b.isdefault = 'yes'`;
    if (estimateColumn) sql += ` AND t1.[${estimateColumn}] = 'no'`;
    sql += `) x WHERE rn <= 2`;
    return sql;
}
// Chunked at a fixed size rather than fetchGroupChunk's rowBudget-derived one — each fincode
// contributes at most 2 rows here regardless of table size, so even a large miss set stays well
// under the row cap without needing a dynamic chunk size.
const SNAPSHOT_PROBE_CHUNK_SIZE = 1000;
async function fetchSnapshotProbe(group, fincodes) {
    const byFincode = new Map();
    for (let i = 0; i < fincodes.length; i += SNAPSHOT_PROBE_CHUNK_SIZE) {
        const chunk = fincodes.slice(i, i + SNAPSHOT_PROBE_CHUNK_SIZE);
        const sql = buildSnapshotProbeSql(group, chunk);
        const data = await runWalletQuery(sql, `[GIA.GET] snapshot-probe ${shortTableName(group.table)} x${chunk.length}`);
        const columns = (data.columns || []).map((c) => c.name);
        for (const row of (data.rows || [])) {
            const f = String(row[0]);
            if (!byFincode.has(f)) byFincode.set(f, []);
            const rows = byFincode.get(f);
            if (rows.length < 2) rows.push({ row, columns });
        }
    }
    return byFincode;
}

async function flushBatch() {
    flushTimer = null;
    const batch = pendingRequests;
    pendingRequests = [];
    if (!batch.length) return;

    try {
        await resolveCompanies(Array.from(new Set(batch.map((r) => r.company))));
    } catch (e) {
        for (const r of batch) r.reject(e);
        return;
    }

    // Anything whose company matched nothing is done here — same answer the per-cell query gave.
    const live = [];
    for (const r of batch) {
        const matches = companyCache.get(r.company);
        if (!matches || !matches.length) { r.resolve({ found: false }); continue; }
        r.fincodes = matches.map((m) => m.fincode);
        const cached = valueCache.get(valueCacheKey(r));
        if (cached && Date.now() - cached.fetchedAt < VALUE_CACHE_TTL_MS) { r.resolve(cached); continue; }
        live.push(r);
    }
    if (!live.length) return;

    // Group by everything that has to be identical for one query to serve them all.
    const groups = new Map();
    for (const r of live) {
        const key = `${r.table}|${r.periodColumn}|${r.modeColumn}|${r.estimateColumn}`;
        let g = groups.get(key);
        if (!g) {
            g = { table: r.table, periodColumn: r.periodColumn, modeColumn: r.modeColumn,
                estimateColumn: r.estimateColumn, columns: new Set(), periods: new Set(),
                fincodes: new Set(), requests: [] };
            groups.set(key, g);
        }
        for (const c of r.candidates) g.columns.add(c);
        if (r.periodLiteral) g.periods.add(r.periodLiteral);
        for (const f of r.fincodes) g.fincodes.add(f);
        g.requests.push(r);
    }

    for (const g of groups.values()) {
        g.columns = Array.from(g.columns);
        g.periods = Array.from(g.periods);
        const fincodes = Array.from(g.fincodes);
        // Rows come back as fincodes x periods, so chunk the fincodes to stay under the row cap.
        const perCompany = Math.max(1, g.periods.length);
        const chunkSize = Math.max(1, Math.floor(rowBudget / perCompany));
        try {
            const found = new Map();
            for (let i = 0; i < fincodes.length; i += chunkSize) {
                const part = await fetchGroupChunk(g, fincodes.slice(i, i + chunkSize));
                for (const [k, v] of part) found.set(k, v);
            }

            // Walk each request's own candidate companies in order and take the first that
            // actually has a row for the period asked for — what the old query's "TOP 1 after the
            // join" did (see resolveCompanies). Other requests' fincodes are in the same response
            // but are never considered here. Exact misses are set aside rather than resolved right
            // away — but only when this table HAS a period column to have missed on at all; a
            // group with none (periodColumn === "", periodLiteral always "" too) already matched
            // every fincode's one-and-only row above, so there's nothing left for the fallback
            // below to apply to.
            const matchedByRequest = new Map();
            const misses = [];
            for (const r of g.requests) {
                let match = null;
                for (const f of r.fincodes) {
                    match = found.get(`${f}|${r.periodLiteral || ""}`);
                    if (match) break;
                }
                if (match) matchedByRequest.set(r, match);
                else if (g.periodColumn) misses.push(r);
                else r.resolve({ found: false });
            }

            // Snapshot-metric fallback (see fetchSnapshotProbe's own comment) — one extra query
            // for this whole group's misses together, not one per cell.
            if (misses.length) {
                const missedFincodes = Array.from(new Set(misses.flatMap((r) => r.fincodes)));
                const probe = await fetchSnapshotProbe(g, missedFincodes);
                for (const r of misses) {
                    let rows = null;
                    for (const f of r.fincodes) {
                        rows = probe.get(f);
                        if (rows && rows.length) break;
                    }
                    // Exactly one row for this company in the whole table right now — a snapshot,
                    // used regardless of which period it's actually dated. Two rows means the
                    // table genuinely has more than one period for this company, so the period
                    // originally asked for really is missing — left as the same "not found" as
                    // before.
                    if (rows && rows.length === 1) matchedByRequest.set(r, rows[0]);
                    else r.resolve({ found: false });
                }
            }

            for (const [r, match] of matchedByRequest) {
                // First non-null across the request's own candidate columns — the COALESCE the
                // old per-cell SQL did, applied per request rather than per query.
                let value = null;
                for (const c of r.candidates) {
                    const idx = match.columns.indexOf(c);
                    if (idx >= 0 && match.row[idx] !== null && match.row[idx] !== undefined) { value = match.row[idx]; break; }
                }
                const result = { found: true, value, fetchedAt: Date.now() };
                valueCache.set(valueCacheKey(r), result);
                r.resolve(result);
            }
        } catch (e) {
            for (const r of g.requests) r.reject(e);
        }
    }
}

// Called by GET() in place of its old per-cell fetch. Identical pending keys share one promise, so
// duplicate cells never cost two lookups even inside a single burst.
function enqueueValue(request) {
    return new Promise((resolve, reject) => {
        pendingRequests.push({ ...request, resolve, reject });
        if (pendingRequests.length >= MAX_BATCH_REQUESTS) {
            if (flushTimer) { clearTimeout(flushTimer); flushTimer = null; }
            flushBatch();
        } else if (!flushTimer) {
            flushTimer = setTimeout(flushBatch, BATCH_WINDOW_MS);
        }
    });
}

// Validates + enqueues one resolveGetArgs()/resolveTableColumnArgs() result. Shared by getInner's
// primary lookup and its consensus-estimate fallback (see resolveGetArgs) so both go through the
// exact same table/column safety checks.
async function fetchResolvedValue(rawCompany, resolved) {
    const safeTable = safeIdentifier(resolved.table);
    const isDefaultDatabaseTable = safeTable && /^GIAStock_Data\.dbo\.[A-Za-z_][A-Za-z0-9_]*$/.test(safeTable);
    if (!isDefaultDatabaseTable) return { error: "GET_ERROR: invalid or disallowed table" };
    const candidates = String(resolved.column).split("|").map(safeColumnName).filter(Boolean);
    if (!candidates.length) return { error: "GET_ERROR: invalid column" };
    return enqueueValue({
        company: rawCompany,
        table: safeTable,
        column: resolved.column,
        candidates,
        periodColumn: resolved.periodColumn || "",
        periodLiteral: resolved.periodLiteral || "",
        modeColumn: resolved.modeColumn || "",
        estimateColumn: resolved.estimateColumn || "",
    });
}

// Cross-bundle handle, same pattern as taskpane.js's own window.__goiaChatBridge — the add-in runs
// a SharedRuntime, so the task pane shares this page and can drop these caches (e.g. behind a
// future "Refresh values" control) and then force a recalculation.
if (typeof window !== "undefined") {
    window.__giaGetBridge = {
        clearCache: () => { valueCache.clear(); companyCache.clear(); },
        stats: () => ({ values: valueCache.size, companies: companyCache.size, rowBudget }),
    };
}

// Dev note (not shown in Excel — the JSDoc block below this is what Excel's argument helper
// displays, kept deliberately plain for an end user; this comment is where the technical detail
// about the last 4 arguments lives instead). `quarter` is the one argument an everyday quarterly
// formula actually needs. `table`/`column`/`periodLiteral` are power-user escape hatches
// (see resolveGetArgs) — `table`+`column` are used internally by the Table Builder's own grid
// generator for a metric the registry can't resolve on its own, and `periodLiteral` isn't
// generated by anything in this app today; a typical hand-typed formula never needs any of
// the three.
/**
 * Looks up one financial figure for a company — type =GIA.GET(company, metric, year) and it
 * fills in on its own, and updates again whenever you change the company, metric, or year.
 * @customfunction
 * @helpUrl https://goindia-addin.netlify.app/help.html#get
 * @param {string} companyName The company's name, e.g. "Tata Motors".
 * @param {string} metric The financial metric to look up, e.g. "Revenue" or "Diluted EPS".
 * @param {number|string} period The year to look up, e.g. 2026 — or click a cell that already
 * has a period like "FY26" or "Q3 FY26" in it.
 * @param {number} [quarter] Only for a quarterly figure: the quarter number, 1-4. Leave this out
 * for the full-year figure.
 * @param {string} [table] Not needed for a normal formula — used internally by this app.
 * @param {string} [column] Not needed for a normal formula — used internally by this app.
 * @param {string} [periodLiteral] Not needed for a normal formula — used internally by this app.
 * @param {CustomFunctions.StreamingInvocation<number|string>} invocation Supplied by Excel
 * itself — never typed by hand in a real formula. Lets the cell show FETCHING_PLACEHOLDER
 * right away instead of Excel's own #BUSY!, then the real value once it's ready.
 */
async function get(companyName, metric, period, quarter, table, column, periodLiteral, invocation) {
    invocation.setResult(FETCHING_PLACEHOLDER);
    invocation.setResult(await getInner(companyName, metric, period, quarter, table, column, periodLiteral));
}

// The real lookup — unchanged from before this was split out, just renamed. get() above is
// now only a thin streaming shim around this; every return value here becomes an
// invocation.setResult() call there instead, with no other change to the logic itself.
async function getInner(companyName, metric, period, quarter, table, column, periodLiteral) {
    try {
        // Passed to the batcher RAW, not pre-escaped: resolveCompanies escapes it once when it
        // builds the LIKE, and escaping here too would double up every apostrophe.
        const rawCompany = String(companyName || "");
        if (!rawCompany) return "GET_ERROR: company name required";

        // A `period` referencing a cell that holds one of this app's own "FY26"/"Q3 FY26" labels
        // (see buildFormulaGrid's Period column in taskpane.js) carries its own quarter, if any —
        // an explicit `quarter` argument only matters for the plain-number `period` form below, so
        // a recognized label decides BOTH outright rather than being merged with it. A hand-typed
        // numeric period (Excel passes that as a real JS number, never a string) never matches here
        // at all, so this never touches the existing plain-number path's own behavior.
        const fiscalLabel = parseFiscalLabel(period);
        const effectivePeriod = fiscalLabel ? fiscalLabel.fiscalYear : period;

        let quarterNo = null;
        if (fiscalLabel) {
            quarterNo = fiscalLabel.quarterNo;
        } else if (quarter !== undefined && quarter !== null && quarter !== "") {
            quarterNo = parseInt(quarter, 10);
            if (!Number.isFinite(quarterNo) || quarterNo < 1 || quarterNo > 4) return "GET_ERROR: quarter must be 1-4";
        }

        const resolved = await resolveGetArgs(metric, effectivePeriod, quarterNo, table, column, periodLiteral);
        if (resolved.error) return `GET_ERROR: ${resolved.error}`;

        // Handed to the batcher rather than fetched here, so a sheet full of these costs one query
        // per TABLE instead of one per cell — see enqueueValue/flushBatch above. identity
        // resolution is WHOAMI's job to prove first — user_id/enterprise_id left unset here on
        // purpose (see runWalletQuery).
        let hit = await fetchResolvedValue(rawCompany, resolved);
        if (hit.error) return hit.error;

        // "estimates if otherwise" (see resolveGetArgs) — the actuals table had no row for this
        // period at all (e.g. a future fiscal year); only now does the consensus-estimate fallback
        // get a try, never ahead of a genuine actual for the same period.
        if (!hit.found && resolved.fallback) {
            const fallbackHit = await fetchResolvedValue(rawCompany, resolved.fallback);
            if (!fallbackHit.error) hit = fallbackHit;
        }
        // The single most common end-user-visible outcome (a typo'd name, or a period the
        // company hasn't reported yet) — kept free of the GET_ERROR: prefix the other branches
        // use, since those are developer/power-user-facing argument mistakes, not this one.
        if (!hit.found) return "Data not available";
        // Coerced to a real Number rather than passed through as-is: many numeric-looking columns
        // in this warehouse are stored as TEXT, so the backend can legitimately hand back
        // "1057219" as a string — returning that AS a string would make Excel treat the cell as
        // text (left-aligned, no numeric formatting applied), not the number it is.
        const value = Number(hit.value);
        if (Number.isFinite(value)) return value;
        // A column can also be GENUINELY categorical/textual (e.g. a status flag or remark column)
        // rather than numeric-looking text. null/undefined/empty string still means "no value"
        // (the existing error), but anything else that fails to parse as a number is a real string
        // value, not an error — return it as text instead of rejecting it.
        if (hit.value === null || hit.value === undefined || hit.value === "") {
            return "GET_ERROR: non-numeric value returned";
        }
        return String(hit.value);
    } catch (e) {
        return `GET_ERROR: ${e.message}`;
    }
}

// ── ENTITY: the generalized, non-Company counterpart to GET() ─────────────────────────────────
// GET()/resolveGetArgs/buildBatchSql are all hardcoded to one shape: join through basic_info on
// fincode. That's fine for companies, but a sector's metric isn't a column at all — it's a ROW in
// a separate catalog table (thurro_metrics2), with the actual value in a THIRD table
// (thurro_data2) keyed by that row's own id. Different entity types' tables are built by
// different people with no enforced shape, and a future one might need more hops than this —
// so instead of hardcoding a second shape here, entity-registry.json (fetched from S3, same
// bucket/convention as table-entity-map.json — see ENTITY_REGISTRY.md) describes each entity
// type as an ordered list of small, single-table queries ("resolve_steps"), each one's result
// feeding the next. This function has no knowledge of "sector" or "thurro_*" anywhere — it only
// reads table/column names out of whatever registry entry it's given.
//
// Every `{{name}}` placeholder in a step's SQL is a VALUE, substituted by substituteEntityValues
// below as an escaped, quoted literal (reusing escapeSqlLiteral) — never raw SQL text, regardless
// of whether the value came from a dropdown, a hand-typed formula, or an LLM. The registry file
// only ever decides which tables/columns exist in the chain; it can never make a user-supplied
// string become part of the query's structure.
//
// The ONE exception — a metric name that has to become a COLUMN to select (PMS: metric_type
// "column", same shape GET()'s own `column` override has) — is handled by a dedicated
// "validate_column" step kind (see runEntitySteps below), never a plain substitution: the
// candidate is checked against the table's REAL, LIVE columns first (fetchRealTableColumns, the
// same authoritative INFORMATION_SCHEMA source resolveGetArgs' own templated-table fallback
// already uses), and only an exact match is ever allowed through. Only once validated does it
// get substituted — as `{{{tripleBrace}}}`, raw/unquoted, since by then it's a real identifier,
// not a value — never as the plain `{{name}}` form.
const ENTITY_REGISTRY_URL = "https://ir-feed.s3.ap-south-1.amazonaws.com/excel-addin-metadata/entity-registry.json";
// Cache the in-flight promise, not just the resolved value — same reasoning as loadTableSchema's
// own comment: a REJECTED promise must not stay cached, or one transient S3 blip would
// permanently break every GIA.ENTITY() call for the rest of the session (the existing .catch()
// below still resets it immediately on failure, same as before).
//
// On TOP of that, re-fetches every 5 minutes even on success — this runtime is long-lived (it
// can outlive several task-pane reloads, for the whole Excel session — see functions.js's own
// header comment), so without this, editing entity-registry.json would never be seen by GIA.
// ENTITY() until Excel itself restarted. Matches taskpane.js's own getEntityRegistry(), same TTL,
// same reasoning: a plain ~7KB S3 GET, cheap enough to refetch this often.
let entityRegistryPromise = null;
let entityRegistryCachedAt = 0;
const ENTITY_REGISTRY_CACHE_TTL_MS = 5 * 60 * 1000;
function loadEntityRegistry() {
    if (!entityRegistryPromise || Date.now() - entityRegistryCachedAt >= ENTITY_REGISTRY_CACHE_TTL_MS) {
        entityRegistryCachedAt = Date.now();
        // cache: "no-cache" revalidates against S3 instead of letting the browser serve its own
        // cached copy (304 when unchanged, so effectively free). This one matters most of the
        // three: GIA.ENTITY() resolves its steps from here, so a stale copy means live formulas
        // evaluating against an OLD resolve_steps/SQL definition — silently wrong values rather
        // than a visible error, and not fixed by reloading the task pane.
        entityRegistryPromise = fetch(ENTITY_REGISTRY_URL, { cache: "no-cache" }).then((res) => {
            if (!res.ok) throw new Error(`entity registry fetch returned ${res.status}`);
            return res.json();
        });
        entityRegistryPromise.catch(() => { entityRegistryPromise = null; });
    }
    return entityRegistryPromise;
}
// Replaces every {{name}} in a step's SQL with an escaped, quoted literal from `values` — the
// ONE place user-supplied text ever reaches a query, and it only ever lands inside quotes as
// data, never as table/column syntax. Throws (never silently produces bad SQL) if the step asks
// for a name nothing has resolved yet, which would be a registry authoring mistake, not a user
// input problem.
function substituteEntityValues(sql, values) {
    // {{{name}}} (triple brace) first — RAW, no quotes, no escaping. Only ever reached for a
    // name a "validate_column" step already confirmed is a real column on a real table (see
    // runEntitySteps below); matched before the double-brace pattern so a {{{x}}} isn't torn
    // apart as "{" + a {{x}} match + "}".
    const withIdentifiers = sql.replace(/\{\{\{(\w+)\}\}\}/g, (match, name) => {
        if (!(name in values)) throw new Error(`"${name}" isn't available yet for this step`);
        return String(values[name]);
    });
    return withIdentifiers.replace(/\{\{(\w+)\}\}/g, (match, name) => {
        if (!(name in values)) throw new Error(`"${name}" isn't available yet for this step`);
        return `'${escapeSqlLiteral(values[name])}'`;
    });
}
// Walks one entity type's resolve_steps in order — each step's own single-table query, run
// through the SAME shared runWalletQuery() GET() already uses (so it shares that one global
// serialization; see runWalletQuery's own comment on why concurrent calls can't be trusted).
// No batching across cells yet (see ENTITY_REGISTRY.md's own note) — correct, just not optimized
// for a sheet with many GIA.ENTITY() cells; add batching later if real usage shows it's needed.
//
// A step defaults to a plain query (run its "sql", take the first row's first column) unless it
// declares one of these "kind"s:
//   - "validate_column" — a metric name that has to become a column to SELECT rather than a
//     value to compare against (see substituteEntityValues' own comment above for why this can't
//     be a plain substitution).
//   - "json_path_value" — Operational AND F&O's own per-company/per-contract JSON (one blob on
//     S3, not a SQL table at all) — fetching that file and walking it BOTH moved server-side (see
//     runEntityJsonLookup above and backend/routers/wallet.py's own _run_json_path), so this step
//     just hands step.path + whatever's resolved so far to /excel_entity_json_lookup and stores
//     back whatever value it returns. A new JSON-backed entity, however differently shaped,
//     needs only a new "path" written in its own registry entry — see _run_json_path's own
//     docstring for the three operations ("get"/"flatten"/"find") a path can chain.
//   - "json_flat_value" — a FLAT, single-level JSON object (Mutual Fund Scheme:
//     mf_fund_alldatapoints.data, one blob per scheme with ~150 top-level keys, no sections/
//     periods nesting at all) — looks up ONE already-resolved key name directly as a property.
//     Parses its own JSON text itself if it hasn't been parsed yet (so a plain SQL step can just
//     hand this the raw column value straight from the database, no separate "parse" step
//     needed). Never needs a validate-style step first the way a raw SQL identifier would — a
//     JS property lookup can't be hijacked into executing anything, unlike pasting text into SQL,
//     so an unresolvable key just produces a "no value" error rather than any kind of injection
//     risk.
//   - "multi_source_value" — IPO: the SAME conceptual metric lives in a DIFFERENT table under a
//     DIFFERENT column name depending on the entity's own stage (upcoming/live/listed) and
//     exchange (NSE/BSE). step.sources is an ORDERED list of literal, registry-authored
//     {table, entity_name_column, where_extra, metric_columns, stage} — tries each in turn,
//     skipping any that don't even map the requested metric, and uses the first one that actually
//     has a row. metricName is used ONLY as a JS object-key lookup into metric_columns (same safe
//     pattern "json_flat_value" already uses) — it never reaches SQL itself; the column name that
//     does always comes from that map's own value, registry-authored, never from metricName
//     directly. A metric mapped ONLY by "pre_listing" sources (never by any "post_listing" one) is
//     a genuine, permanent data-coverage gap once an IPO lists (the feed itself stops carrying
//     it) — that case gets a plain, human-readable message instead of the generic "no match at
//     step" error; see the { plain: true } return below.
//   - "split_compound_metric" — F&O: metricName itself is a compound
//     "<instrument_name>|<field_key>" string (no spare argument slot exists for "which contract"),
//     split apart into named values here before anything else runs. Generic, not F&O-specific —
//     any entity whose metricName needs to carry more than one piece of identity can reuse it.
async function runEntitySteps(entry, seedValues) {
    const steps = entry.resolve_steps || [];
    const values = Object.assign({}, seedValues);
    for (const step of steps) {
        for (const need of step.needs || []) {
            if (!(need in values)) throw new Error(`step "${step.name}" needs "${need}", which hasn't been resolved yet — check entity-registry.json's step order`);
        }
        if (step.kind === "validate_column") {
            const candidate = String(values[step.column_value] || "");
            const realColumns = await fetchRealTableColumns(step.table);
            if (!realColumns.includes(candidate)) {
                return { error: `"${candidate}" isn't a real column on ${step.table}` };
            }
            values[step.produces] = candidate;
            continue;
        }
        if (step.kind === "json_flat_value") {
            const raw = values[step.json_value];
            let obj;
            try {
                obj = typeof raw === "string" ? JSON.parse(raw) : raw;
            } catch (e) {
                return { error: `step "${step.name}"'s JSON didn't parse: ${e.message}` };
            }
            const key = String(values[step.key_value] || "");
            const found = obj && typeof obj === "object" ? obj[key] : undefined;
            if (found === undefined || found === null) return { error: ENTITY_NO_MATCH_MESSAGE, plain: true };
            values[step.produces] = found;
            continue;
        }
        if (step.kind === "multi_source_value") {
            // IPO: a company's own data lives in a DIFFERENT table depending on its stage
            // (upcoming/live/listed) and exchange (NSE/BSE), each with differently-NAMED columns
            // for the same concept ("issue start date" is issueStartDate on NSE, StartDate on
            // BSE). step.sources is an ORDERED list of { table, entity_name_column, where_extra,
            // metric_columns } — table/entity_name_column/where_extra are always literal text
            // written directly in the registry (same "table/column names are never a
            // placeholder" rule every other step already follows); metric_columns maps the
            // GENERIC metric label to that one source's real column name. Tries each source in
            // turn, skipping any that don't even map this metric at all (so an "upcoming"-only
            // company is never queried for "Listing Date" against a table that could never have
            // it), and returns the first source that actually has a row. metricName is used ONLY
            // as a plain JS object-key lookup into that static, registry-authored map — same safe
            // pattern "json_flat_value" already uses — never concatenated into SQL itself; the
            // column name that reaches SQL always comes from the map's own value, not from
            // metricName directly.
            const metricNameWanted = String(values[step.metric_name_value] || "");
            let found = false;
            let mappedByPostListingSource = false;
            let mappedByPreListingSourceOnly = false;
            for (const source of (step.sources || [])) {
                const realColumn = source.metric_columns && source.metric_columns[metricNameWanted];
                if (!realColumn) continue; // this source has no column for this metric at all
                if (source.stage === "post_listing") mappedByPostListingSource = true;
                else mappedByPreListingSourceOnly = true;
                let sqlTemplate = `SELECT ${safeIdentifier(realColumn)} FROM ${source.table} WHERE ${safeIdentifier(source.entity_name_column)} = {{${step.entity_name_value}}}`;
                if (source.where_extra) sqlTemplate += ` AND (${source.where_extra})`;
                const sql = substituteEntityValues(sqlTemplate, values);
                const data = await runWalletQuery(sql, `[GIA.ENTITY] ${step.name}: ${source.table}`);
                const row = (data.rows || [])[0];
                if (row && row[0] !== null && row[0] !== undefined) {
                    values[step.produces] = row[0];
                    found = true;
                    break;
                }
            }
            if (!found) {
                // A metric mapped only by pre-listing sources (step.sources' own "stage" field,
                // registry-authored) was never going to be found for a company that's already
                // listed — the feed simply stops carrying it once an IPO moves to the historical
                // archive. That's a data-coverage gap, not a lookup mistake, so it gets a plain,
                // end-user-facing explanation instead of the generic ENTITY_NO_MATCH_MESSAGE.
                if (mappedByPreListingSourceOnly && !mappedByPostListingSource) {
                    return {
                        error: `"${metricNameWanted}" is only tracked while an IPO is upcoming or currently open — it isn't retained once the IPO lists and moves into the historical archive.`,
                        plain: true,
                    };
                }
                return { error: ENTITY_NO_MATCH_MESSAGE, plain: true };
            }
            continue;
        }
        if (step.kind === "split_compound_metric") {
            // F&O: GIA.ENTITY()'s fixed 4-argument shape has no separate slot for "which
            // contract" — the metricName argument is a compound "<instrument_name>|<field_key>"
            // string (e.g. "360ONE26NOV840CE|close_price"), split back apart HERE, before any of
            // the steps that actually need the two halves separately. Generic — reusable by any
            // future entity whose metricName needs to carry more than one piece of identity, not
            // hardcoded to F&O's own separator/field names.
            const raw = String(values[step.value_value] || "");
            const sep = step.separator || "|";
            const parts = raw.split(sep).map((s) => s.trim());
            const names = step.into || [];
            for (let i = 0; i < names.length; i++) values[names[i]] = parts[i] !== undefined ? parts[i] : "";
            continue;
        }
        if (step.kind === "normalize_date") {
            // Every date-keyed entity's own fetch_value/list_periods_for_entity compares against
            // ONE canonical spelling — CONVERT(VARCHAR(10), col, 23), i.e. ISO "yyyy-mm-dd" (see
            // Bulk/Block Deals' own entity-registry.json comment on why that CONVERT exists at
            // all). A period cell doesn't always arrive in that exact spelling though — reported
            // live: TableGPT's own "flip rows and columns" edit (the free-form Excel tool loop,
            // not the deterministic Table Builder) rewrote an already-working "10-12-2026" header
            // as "10/12/2026", silently breaking every formula under it. Rather than chase down
            // every place that could introduce a different separator, this accepts DD-MM-YYYY or
            // DD/MM/YYYY (either separator, the convention every date-keyed period picker in this
            // app already uses) and reduces it to the ISO form the SQL actually needs. Anything
            // that doesn't match this one shape (already ISO, or some other spelling entirely) is
            // passed through untouched — the SQL comparison then simply matches or doesn't, same
            // as before this step existed, never silently misreading a date it isn't sure about.
            const raw = String(values[step.value_value] || "").trim();
            const m = raw.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
            values[step.produces] = m ? `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}` : raw;
            continue;
        }
        if (step.kind === "json_path_value") {
            // Operational AND F&O both resolve through this one step kind now — see the module
            // comment on runEntityJsonLookup above, and backend/routers/wallet.py's own
            // _run_json_path (the ONE generic "get"/"flatten"/"find" engine both entities' own
            // registry "path" lists are written against). Nothing is fetched or walked here any
            // more — this just hands the already-resolved URL + this step's own "path" + every
            // value resolved so far to the backend and returns whatever it sends back.
            const url = String(values[step.url_value] || "");
            if (!url) return { error: `no URL available for step "${step.name}"` };
            let resp;
            try {
                resp = await runEntityJsonLookup(url, entry.metrics_json_url_prefix, step.path || [], values);
            } catch (e) {
                return { error: `step "${step.name}" failed: ${e.message}` };
            }
            if (resp && resp.error) return { error: resp.error, plain: true };
            if (!resp || resp.value === undefined || resp.value === null) {
                return { error: ENTITY_NO_MATCH_MESSAGE, plain: true };
            }
            values[step.produces] = resp.value;
            continue;
        }
        // Every "kind" handled above either returns or continues, so reaching here is meant to mean
        // "this is a plain SQL step". It also catches a step whose kind THIS build doesn't
        // implement — and that is not hypothetical: entity-registry.json is fetched live from S3
        // (ENTITY_REGISTRY_URL) by EVERY shipped version at once, so a registry that starts using a
        // step kind added after some older build went out is handed to that older build too. Without
        // this guard it falls straight into substituteEntityValues(undefined, ...) and throws a bare
        // "Cannot read properties of undefined (reading 'replace')" TypeError — no step name, no
        // kind, nothing pointing at the real cause (an out-of-date add-in). Fail readably instead.
        if (typeof step.sql !== "string" || !step.sql) {
            if (step.kind) {
                return {
                    error:
                        `step "${step.name}" needs a newer version of this add-in ` +
                        `(it uses "${step.kind}", which this build doesn't support)`,
                };
            }
            return { error: `step "${step.name}" has no SQL to run` };
        }
        const sql = substituteEntityValues(step.sql, values);
        const data = await runWalletQuery(sql, `[GIA.ENTITY] ${step.name}`);
        const row = (data.rows || [])[0];
        if (!row || row[0] === null || row[0] === undefined) {
            return { error: ENTITY_NO_MATCH_MESSAGE, plain: true };
        }
        values[step.produces] = row[0];
    }
    return { values };
}

/**
 * The general-purpose counterpart to GET(), for an entity that isn't a company — e.g. a sector.
 * Resolution is driven entirely by entity-registry.json; this function has no built-in knowledge
 * of any specific entity type's tables (see the block comment above).
 * @customfunction ENTITY
 * @helpUrl https://goindia-addin.netlify.app/help.html#entity
 * @param {string} entityType The entity type, e.g. "Sector" — must match entity-registry.json.
 * @param {string} entityName The entity's own name, e.g. a sector name.
 * @param {string} metricName The metric's name, exactly as shown in the Formula Picker's metric list for that entity.
 * @param {string} period The period to look up — pick it from the Formula Picker rather than guessing the format, since it varies by metric.
 * @param {CustomFunctions.StreamingInvocation<number|string>} invocation Supplied by Excel
 * itself — never typed by hand in a real formula. Lets the cell show FETCHING_PLACEHOLDER
 * right away instead of Excel's own #BUSY!, then the real value once it's ready.
 */
async function entityGet(entityType, entityName, metricName, period, invocation) {
    invocation.setResult(FETCHING_PLACEHOLDER);
    invocation.setResult(await entityGetInner(entityType, entityName, metricName, period));
}

// The real lookup — unchanged from before this was split out, just renamed. entityGet() above
// is now only a thin streaming shim around this; every return value here becomes an
// invocation.setResult() call there instead, with no other change to the logic itself.
async function entityGetInner(entityType, entityName, metricName, period) {
    try {
        if (!entityType) return "GET_ERROR: entity type required";
        if (!entityName) return "GET_ERROR: entity name required";
        if (!metricName) return "GET_ERROR: metric name required";
        if (!period) return "GET_ERROR: period required";

        const registry = await loadEntityRegistry();
        const entry = (registry.entity_types || []).find((e) => e.entity === entityType);
        if (!entry) return `GET_ERROR: "${entityType}" isn't a known entity type`;
        const steps = entry.resolve_steps;
        if (!Array.isArray(steps) || !steps.length) return `GET_ERROR: "${entityType}" has no resolve_steps defined`;

        const result = await runEntitySteps(entry, { entityName, metricName, period });
        // "plain" (set only by multi_source_value's data-coverage-gap case) is a known,
        // end-user-facing condition rather than a developer/argument mistake, so it's shown as-is
        // instead of wrapped in the GET_ERROR: prefix those other cases use.
        if (result.error) return result.plain ? result.error : `GET_ERROR: ${result.error}`;

        // Whatever the LAST step produced is the answer — read dynamically from its own
        // "produces" name rather than assuming every registry entry calls it "value".
        const raw = result.values[steps[steps.length - 1].produces];
        const value = Number(raw);
        if (Number.isFinite(value)) return value;
        if (raw === null || raw === undefined || raw === "") return "GET_ERROR: non-numeric value returned";
        return String(raw);
    } catch (e) {
        return `GET_ERROR: ${e.message}`;
    }
}

/**
 * SPIKE ONLY. No network call — a hardcoded 2D array to prove dynamic-array spilling works at
 * all before GET even needs to.
 * @customfunction
 * @helpUrl https://goindia-addin.netlify.app/help.html#diagnostic
 * @returns {string[][]} A 3-row x 2-column table.
 */
function getTable() {
    return [
        ["Company", "Revenue"],
        ["Reliance Industries Ltd.", "1057219"],
        ["Tata Motors Ltd.", "83855"],
    ];
}
