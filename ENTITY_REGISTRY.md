# Entity Registry — maintenance guide

## What this is

`src/taskpane/entity-registry.json` tells `GIA.ENTITY()` (in `functions.js`) and the Formula
Picker's metric dropdown (in `taskpane.js`) how to look up a metric for an entity that isn't a
company — Sector today, more later (PMS, Mutual Funds, ...). Different entity types' tables were
(and will keep being) built by different people with no shared shape, so instead of hardcoding
each one's table/column names into the app, this file describes each entity type as an ORDERED
LIST OF SMALL, SINGLE-TABLE QUERIES — each step's result feeding the next. Adding a new entity
type (or a deeper chain for an existing one) means adding to this file, never writing new code in
`functions.js` or `taskpane.js`.

**Two copies exist, on purpose** — same convention as `table-entity-map.json` (see
`TABLE_ENTITY_MAP.md`):
- `src/taskpane/entity-registry.json` — the **source of truth**, committed to this repo, reviewed
  and diffed like any other file. Never imported/bundled by webpack.
- `https://ir-feed.s3.ap-south-1.amazonaws.com/excel-addin-metadata/entity-registry.json` — a
  **public, unauthenticated-GET copy** of the exact same file, fetched by the add-in at runtime —
  by `functions.js`'s own `loadEntityRegistry()` (what `GIA.ENTITY()` actually reads at eval time)
  and by `taskpane.js`'s `getEntityRegistry()` (what the Formula Picker's dropdown reads), each
  cached independently (24h in `functions.js`'s in-memory promise cache; 24h in `taskpane.js`'s
  `localStorage`, same pattern as its own `qd_table_entity_map_cache_v1`). **The app never reads
  the repo file directly — editing it alone does nothing until you re-upload it.**

## Re-uploading after an edit

Edit the repo file, then run the upload script — it reads your AWS credentials from
`s3_credentials.txt` (one folder above the repo), uploads, and verifies the result by downloading
it back:

```
python "G:\GoIndia Add-in\entity-registry-sync\upload_entity_registry.py"
```

That script's own comments explain every step it takes in plain language — read it if you want
the full picture, nothing here duplicates it.

## Three shapes: `metric_type: "row"` vs `"column"` vs `"dynamic"`

- **`"row"`** (Sector) — a metric is a ROW in a separate catalog table (`thurro_metrics2`), so
  picking a metric ALREADY names a specific entity instance (which sector) — the Formula Picker
  shows one Line Item per (entity instance × metric), and once picked there's nothing left to
  choose but the period. `list_all_metrics` returns (metricId, entityName, metricLabel) per row —
  `taskpane.js`'s `dtFnEnsureEntityGroupsLoaded` turns the entityName into that item's own
  `sectionLabel` (display is just the metric's own label, not prefixed by it), so the Line Item
  popup groups a "row"-type entity's items under a grey header per entity instance (e.g. one
  header per sector, metrics listed under it) — the SAME generic grouping
  `dtFnRenderMetricModalItems` already applies to any item carrying a `sectionLabel`, regardless
  of which `metric_type` produced it (Operational's own JSON sections use it too — see below).
  `list_all_metrics`'s own `ORDER BY` should sort by entityName first (then the metric label) so
  each instance's rows arrive already adjacent — `taskpane.js` also re-sorts the SAME way
  defensively, so this isn't load-bearing, just keeps the SQL and the UI in agreement.
- **`"column"`** (PMS, MTF, Bulk/Block Deals, Mutual Fund Scheme, IPO, Earnings Calls,
  Upcoming Results, FII/DII Activity) — a metric is one of a small, FIXED set of real columns, shared by every
  instance of that entity (same shape Company's own metrics have — "Total AUM" means the same
  column no matter which PMS provider). The Formula Picker shows one GENERIC Line Item per metric,
  and picking one still needs a specific instance picked separately, via its own "Entity" field,
  same role the Company field plays for Company metrics. Entity resolution is normally a row
  lookup by name on a dedicated instances table (PMS: `pms_name` -> `id` on its own providers
  table; Mutual Fund Scheme: `mf_scheme_details_mstar`'s own `FSCBI-FundName` -> `FSCBI-ISIN`,
  since `mf_fund_alldatapoints` itself has no name column at all; Upcoming Results: plain
  `basic_info`'s own `COALESCE(s_name, CompName)` -> `fincode`, the SAME company resolution every
  normal Company-shaped table already uses) — but MTF, Bulk/Block Deals, Earnings Calls, and
  FII/DII Activity resolve directly against their
  OWN one data table instead (no separate instances table exists for any of them, and FII/DII
  Activity isn't even per-company data at all — its "entity" is just the `Category` column's own
  two real values, `'FII/FPI'`/`'DII'`): MTF matches `mtf_daily.company_name_raw` uniformly for
  every row (its `fincode` is NULL for some); Bulk/Block Deals matches
  `bulk_block_record.Company_Name` -> its own `FINCODE`, since that table carries both directly;
  Earnings Calls matches `earning_calendar_master.company_name` -> its own `fincode` directly, no
  join needed (that one table already carries company_name/symbol/sector/calendar_id/year/quarter
  together); FII/DII Activity matches `Provisional_Data.Category` directly, no id at all
  (`list_entities` just returns the category text as both its own id and name). Period is also NOT
  always a fiscal year/quarter the way PMS's
  `data_year`/`data_month` are — Bulk/Block Deals' period is the deal's own calendar date
  (`UPD_TIME`, a real `DATE`/`DATETIME` column — NOT already plain text, confirmed live after a
  bare `UPD_TIME = {{period}}` comparison threw a SQL conversion error; truncated to a plain
  `yyyy-mm-dd` string via `CONVERT(VARCHAR(10), …, 23)` everywhere it's read or compared, same as
  MTF's own `trade_date`), and FII/DII Activity's is the day's own `Report_Date` (a real
  `DATETIME`, always midnight, truncated to a plain date string the same way); Earnings
  Calls' and Upcoming Results' periods are each entity's own scheduled/expected date
  (`earning_datetime`, `year_quarter` respectively) — and, since every row in both is a FUTURE
  date (both `list_entities` queries filter to `date/earning_datetime >= today`), their
  `list_periods_for_entity` is ordered ASCENDING (soonest first), the OPPOSITE of every other
  entity's "most recent first" — "latest" has to mean "the next upcoming one," not "the
  furthest-out one"; Mutual Fund Scheme's and IPO's are both effectively a
  no-op (Mutual Fund Scheme: one row per scheme, continuously refreshed —
  `list_periods_for_entity` still surfaces that row's own `DateInserted` as the single choice, for
  interface consistency, but the fetch step never actually filters by it; IPO: there's no period
  dimension AT ALL — an IPO happens once — so `list_periods_for_entity` is a literal `SELECT
  'Latest' AS period`, not even a real query against the entity's own tables) — exactly why these
  entity types live in `GIA.ENTITY()` and not `GIA.GET()` (see the hard rule section below and
  `functions.js`'s own `isDefaultDatabaseTable` check — GET() is financial metrics/companies
  only). The metric catalog ITSELF can also come from a live query instead of a static
  `available_metrics` array — see `ui_queries.list_available_metrics` below — which Mutual
  Fund Scheme uses (Earnings Calls and Upcoming Results both use a small, hand-curated
  `available_metrics` array instead — neither table has enough real columns worth exposing to need
  a live INFORMATION_SCHEMA query). Mutual Fund Scheme's values come out of an already-fetched flat JSON blob
  (`mf_fund_alldatapoints.data`) via the `"json_flat_value"` step kind, rather than a real SQL
  column. IPO goes a step further still: the SAME conceptual metric ("Issue Start
  Date") has a DIFFERENT real column name depending on which of five tables the company's own IPO
  currently lives in (its stage — upcoming/live/listed — and exchange, NSE or BSE) — handled by
  the `"multi_source_value"` step kind, which tries each source table in the order listed and uses
  the first one that both maps that metric AND has a matching row (see IPO's own entry below). Any
  of this is just `resolve_steps`/`ui_queries` SQL (plus, for Mutual Fund Scheme and IPO, those
  step kinds) — no other code difference in `functions.js`/`taskpane.js` for any of the six.
- **`"dynamic"`** (Operational, F&O) — ENTITY-first, the reverse of the other two. There's no
  cross-entity metrics catalog at all — one JSON blob per company (`operational2_dashboard`'s
  `metrics_json` column, a full URL), and a company's own metric list only exists once that JSON
  is fetched and parsed. So the Formula Picker's "Operational" group shows COMPANIES
  (`list_entities`), and picking one is a FINAL Line Item pick (same as the other two shapes) —
  it does not drill the Line Item list any further. Which metric comes next is picked in its own
  separate field (`#fnDynamicMetricField`), scoped to that one company's JSON (fetched+parsed via
  `dtFnLoadDynamicMetricItems`) — keeping the big searchable Line Item list itself just company
  names, instead of mixing in however many metrics each company's JSON happens to carry. Periods
  come straight out of that same JSON per metric (each metric's own `data` array) — no separate
  period query exists or is needed, unlike the other two shapes.

  F&O reuses this SAME "entity-first, metric picked afterward" idea but with a genuinely different
  JSON shape underneath, requiring its own UI code path and two new step kinds (not just new
  `resolve_steps` text):
  - **Entity = TICKER, not one JSON blob.** One ticker has MANY expiry-scoped blobs (one
    `fo_bhavcopy_s3_index` row per ticker+expiry+exchange), so `#fnDynamicMetricField` fetches
    ALL of them for the picked ticker (`ui_queries.list_json_urls_for_entity` — **plural**, unlike
    every other `"dynamic"` entity's singular `get_metrics_json_url_for_entity` — see
    `taskpane.js`'s `dtFnLoadDynamicJsonList`), not just one.
  - **No named metrics array at all.** Each blob's `contracts` is a dict keyed by `fininstrm_id`
    (not an array), and each contract's `days` is a dict keyed by date (not an array of
    `{period, value}` points) holding a FLAT, FIXED set of fields (`open_price`, `close_price`,
    `open_interest`, ...) directly — the field set never varies per contract, so it's declared
    ONCE as `json_shape.fields` and applied uniformly (see `taskpane.js`'s
    `dtFnBuildFlatFieldMetricItems`), rather than discovered per-section the way Operational's own
    metric names are.
  - **`metricName` is a compound string.** `GIA.ENTITY()`'s fixed 4-argument shape has no spare
    slot for "which contract" — `metricName` is `"<instrument_name>|<field_key>"` (e.g.
    `"360ONE26NOV840CE|close_price"`), split back apart by the new `"split_compound_metric"` step
    before anything else runs; the new `"json_dict_path_value"` step then walks the
    object-keyed JSON (`contracts[fininstrmId].days[period][fieldKey]`) instead of
    `"json_metric_value"`'s array-walking. `entityName` (the ticker) rides along for a
    human-readable formula but is never itself used to resolve anything — the compound
    `metricName` alone, via `fo_instrument_master.instrument_name`, fully determines the contract.

## File shape

```jsonc
{
  "entity_types": [
    {
      "entity": "Sector",                 // the entity type name — the Formula Picker's own group header for it
      "metric_type": "row",
      "resolve_steps": [                  // what GIA.ENTITY() runs, in order, to turn (entityName, metricName, period) into a value
        {
          "name": "resolve_entity",       // just a label, for error messages/logs
          "sql": "SELECT id FROM GIS.dbo.thurro_sectors WHERE sector_name = {{entityName}}",
          "needs": ["entityName"],        // which already-resolved values this step's SQL references
          "produces": "entityId"          // the name this step's single returned value is stored under, for LATER steps to use
        }
        // ...more steps, each one allowed to {{reference}} anything an EARLIER step produced
      ],
      "ui_queries": {                     // what the Formula Picker's dropdown runs — never read by GIA.ENTITY() itself
        "list_all_metrics": { "sql": "..." },           // "row" type only: populates the combined metric-search list (no {{...}} needed — no prior selection to reference)
        "list_periods_for_metric": { "sql": "...", "needs": ["metricId"] }  // "row" type only: populates the Period dropdown once a metric is picked
      }
    },
    {
      "entity": "PMS",
      "metric_type": "column",
      "available_metrics": [              // "column" type only: the small, curated, FIXED list of real columns to expose as metrics — id/pms_id/scraped_at etc. deliberately left out
        { "column": "total_aum", "label": "Total AUM" }
      ],
      "resolve_steps": [
        { "name": "resolve_entity", "sql": "...", "needs": ["entityName"], "produces": "entityId" },
        {
          "name": "resolve_metric_column",  // "column" type only: validates metricName against the table's REAL live columns — see the hard rule below
          "kind": "validate_column",
          "table": "GIS.dbo.apmi_pms_extra",
          "column_value": "metricName",     // which already-resolved value holds the candidate column name
          "produces": "metricColumn"
        },
        { "name": "fetch_value", "sql": "SELECT {{{metricColumn}}} FROM ... WHERE pms_id = {{entityId}} AND ...", "needs": ["entityId", "metricColumn", "period"], "produces": "value" }
      ],
      "ui_queries": {
        "list_entities": { "sql": "..." },                                            // "column" type only: populates the generic "Entity" field's own suggestion list
        "list_periods_for_entity": { "sql": "...", "needs": ["entityId"] }             // "column" type only: populates the Period dropdown once an entity instance is picked
      }
    },
    {
      "entity": "Mutual Fund Scheme",
      "metric_type": "column",
      // No "available_metrics" array at all here — see "list_available_metrics" below instead.
      "resolve_steps": [
        { "name": "resolve_entity", "sql": "SELECT TOP 1 [FSCBI-ISIN] FROM GIS.dbo.mf_scheme_details_mstar WHERE [FSCBI-FundName] = {{entityName}}", "needs": ["entityName"], "produces": "schemeIsin" },
        { "name": "get_json_text", "sql": "SELECT data FROM GIS.dbo.mf_fund_alldatapoints WHERE scheme_isin = {{schemeIsin}}", "needs": ["schemeIsin"], "produces": "rawJson" },
        {
          "name": "resolve_metric_key",     // a PLAIN query, no special "kind" — general_name is a VALUE to compare, not raw SQL, same as any other {{name}}
          "sql": "SELECT json_root FROM GIS.dbo.mf_general_name_mapping WHERE general_name = {{metricName}} AND access_type = 'VALUE'",
          "needs": ["metricName"],
          "produces": "jsonKey"
        },
        {
          "name": "extract_value",          // "json_flat_value" type only: a flat (no sections/periods) JSON object — looks up ONE already-resolved key directly
          "kind": "json_flat_value",
          "json_value": "rawJson",          // the already-resolved value holding the JSON — a raw STRING is fine, this kind parses it itself if needed
          "key_value": "jsonKey",
          "needs": ["rawJson", "jsonKey"],
          "produces": "value"
        }
      ],
      "ui_queries": {
        "list_entities": { "sql": "SELECT s.[FSCBI-ISIN], s.[FSCBI-FundName] FROM GIS.dbo.mf_scheme_details_mstar s WHERE s.[FSCBI-ISIN] IN (SELECT DISTINCT scheme_isin FROM GIS.dbo.mf_fund_alldatapoints) ORDER BY s.[FSCBI-FundName]" },  // filtered to schemes that actually have data — live-confirmed only ~2,288 of mf_scheme_details_mstar's ~14,148 registered schemes do; without this, most searchable names would always fail every metric
        "list_available_metrics": {         // "column" type's LIVE alternative to a static available_metrics array — see this shape's own bullet above for why
          "sql": "SELECT general_name FROM GIS.dbo.mf_general_name_mapping WHERE access_type = 'VALUE' ORDER BY general_name"
        },
        "list_periods_for_entity": { "sql": "...", "needs": ["entityId"] }
      }
    },
    {
      "entity": "Earnings Calls",
      "metric_type": "column",
      // Scheduled results-CALL events only (earning_calendar_master) — SQL-only, so no
      // live/streamable/corrected-time (that logic is a Python merge in a FastAPI endpoint, not
      // reachable from here). available_metrics: Symbol, Sector, Calendar ID, Year, Quarter.
      "resolve_steps": [
        { "name": "resolve_entity", "sql": "SELECT TOP 1 fincode FROM GIAStock.dbo.earning_calendar_master WHERE company_name = {{entityName}}", "needs": ["entityName"], "produces": "entityId" },
        { "name": "resolve_metric_column", "kind": "validate_column", "table": "GIAStock.dbo.earning_calendar_master", "column_value": "metricName", "produces": "metricColumn" },
        { "name": "fetch_value", "sql": "SELECT TOP 1 {{{metricColumn}}} FROM GIAStock.dbo.earning_calendar_master WHERE fincode = {{entityId}} AND CONVERT(VARCHAR(19), earning_datetime, 120) = {{period}}", "needs": ["entityId", "metricColumn", "period"], "produces": "value" }
      ],
      "ui_queries": {
        "list_entities": { "sql": "SELECT DISTINCT fincode, company_name FROM GIAStock.dbo.earning_calendar_master WHERE earning_datetime >= CAST(GETDATE() AS DATE) ORDER BY company_name" },
        // ASC, not DESC — every row is a FUTURE date, so "latest" means "soonest", not "furthest out".
        "list_periods_for_entity": { "sql": "SELECT DISTINCT CONVERT(VARCHAR(19), earning_datetime, 120) AS period FROM GIAStock.dbo.earning_calendar_master WHERE fincode = {{entityId}} AND earning_datetime >= CAST(GETDATE() AS DATE) ORDER BY period ASC", "needs": ["entityId"] }
      }
    },
    {
      "entity": "Upcoming Results",
      "metric_type": "column",
      // Announced-but-not-yet-reported results DATES (result_dates), deduped on reschedules by
      // ROW_NUMBER() PARTITION BY (fincode, year_quarter) ORDER BY DateInserted DESC, id DESC = 1.
      // available_metrics: Result Date, Sector. period = year_quarter.
      "resolve_steps": [
        { "name": "resolve_entity", "sql": "SELECT TOP 1 fincode FROM GIAStock_Data.dbo.basic_info WHERE isdefault = 'yes' AND COALESCE(s_name, CompName) = {{entityName}}", "needs": ["entityName"], "produces": "entityId" },
        { "name": "resolve_metric_column", "kind": "validate_column", "table": "GIS.dbo.result_dates", "column_value": "metricName", "produces": "metricColumn" },
        { "name": "fetch_value", "sql": "SELECT TOP 1 {{{metricColumn}}} FROM (SELECT *, ROW_NUMBER() OVER (PARTITION BY fincode, year_quarter ORDER BY DateInserted DESC, id DESC) AS rn FROM GIS.dbo.result_dates WHERE fincode = {{entityId}} AND year_quarter = {{period}}) t WHERE rn = 1", "needs": ["entityId", "metricColumn", "period"], "produces": "value" }
      ],
      "ui_queries": {
        "list_entities": { "sql": "SELECT DISTINCT r.fincode, COALESCE(b.s_name, b.CompName) AS name FROM GIS.dbo.result_dates r JOIN GIAStock_Data.dbo.basic_info b ON b.fincode = r.fincode AND b.isdefault = 'yes' WHERE r.date >= CAST(GETDATE() AS DATE) AND r.fincode IS NOT NULL ORDER BY name" },
        "list_periods_for_entity": { "sql": "SELECT year_quarter AS period FROM (SELECT year_quarter, date, ROW_NUMBER() OVER (PARTITION BY fincode, year_quarter ORDER BY DateInserted DESC, id DESC) AS rn FROM GIS.dbo.result_dates WHERE fincode = {{entityId}} AND date >= CAST(GETDATE() AS DATE)) t WHERE rn = 1 ORDER BY date ASC", "needs": ["entityId"] }
      }
    },
    {
      "entity": "IPO",
      "metric_type": "column",
      "available_metrics": [              // the UNION of every label ANY source below maps — not every source has every metric, and that's fine (see resolve_steps' own comment)
        { "column": "Issue Start Date", "label": "Issue Start Date" }
      ],
      "resolve_steps": [
        {
          "name": "resolve_value",
          "kind": "multi_source_value",    // tries each "sources" entry in order; first one that BOTH maps this metric AND has a matching row wins
          "entity_name_value": "entityName",
          "metric_name_value": "metricName",
          "needs": ["entityName", "metricName"],
          "produces": "value",
          "sources": [                     // table/entity_name_column/where_extra are always literal text written directly here — NEVER a {{placeholder}}, same rule every other step's table/column names already follow
            {
              "table": "GoIndiaStock.dbo.IPO_upcoming",
              "entity_name_column": "company",
              "metric_columns": { "Issue Start Date": "issueStartDate" }   // metric label -> THIS source's own real column name
            },
            {
              "table": "GoIndiaStock.dbo.BSE_live_Issues",
              "entity_name_column": "SecurityName",
              "where_extra": "TypeOfIssue = 'IPO' AND (Stock = 'bse' OR Stock IS NULL)",  // literal boolean SQL, same rule — never built from a {{value}}
              "metric_columns": { "Issue Start Date": "StartDate" }
            }
            // ...more sources, e.g. ipo_past/BSE_Past_Issues for a company that's already listed
          ]
        }
      ],
      "ui_queries": {
        "list_entities": { "sql": "... UNION ... across every source table above ..." },
        "list_periods_for_entity": { "sql": "SELECT 'Latest' AS period" }  // IPO has no real period dimension at all — see this shape's own bullet above
      }
    },
    {
      "entity": "Operational",
      "metric_type": "dynamic",
      "json_shape": {                     // "dynamic" type only: field names for walking the fetched JSON's nested shape — never hardcoded in functions.js/taskpane.js
        "sections_field": "operational_sections", "section_name_field": "section_name", "metrics_field": "metrics", "metric_name_field": "metric_name",
        "data_field": "data", "period_field": "period", "value_field": "value"
      },
      // "section_name_field" is OPTIONAL and read only by taskpane.js (dtFnBuildDynamicMetricItems,
      // for the Line Item popup's own grey sub-group headers — see dtFnRenderMetricModalItems) —
      // functions.js's own value resolution never reads it at all. Leaving it out just means that
      // entity's items render as one flat list in the popup instead of grouped.
      "metrics_json_url_prefix": "https://ir-feed.s3.ap-south-1.amazonaws.com/operational/",  // "dynamic" type only: checked by BOTH functions.js and taskpane.js before fetching — see the hard rule below
      "resolve_steps": [
        { "name": "resolve_entity", "sql": "SELECT fincode FROM ... WHERE CompName = {{entityName}}", "needs": ["entityName"], "produces": "fincode" },
        { "name": "get_json_url", "sql": "SELECT metrics_json FROM GIS.dbo.operational2_dashboard WHERE fincode = {{fincode}}", "needs": ["fincode"], "produces": "metricsJsonUrl" },
        {
          "name": "fetch_json",           // "dynamic" type only: fetches + parses the URL the previous step resolved
          "kind": "fetch_json",
          "url_value": "metricsJsonUrl",
          "produces": "metricsJson"
        },
        {
          "name": "extract_value",        // "dynamic" type only: walks metricsJson's nested arrays using json_shape's own field names
          "kind": "json_metric_value",
          "json_value": "metricsJson",
          "metric_name_value": "metricName",
          "period_value": "period",
          "needs": ["metricsJson", "metricName", "period"],
          "produces": "value"
        }
      ],
      "ui_queries": {
        "list_entities": { "sql": "..." },                                                  // "dynamic" type only: populates the GROUP'S OWN items at first — companies, not metrics
        "get_metrics_json_url_for_entity": { "sql": "...", "needs": ["entityId"] }           // "dynamic" type only: keyed by entityId (already known from list_entities), not entityName
      }
    },
    {
      "entity": "F&O",
      "metric_type": "dynamic",
      "json_shape": {
        "contracts_field": "contracts", "days_field": "days", "instrument_name_field": "instrument_name",
        "fields": [                       // the FIXED set of flat day-level fields — same role "available_metrics" plays for a "column" entity, just nested under json_shape instead
          { "field": "close_price", "label": "Close Price" }
        ]
      },
      "metrics_json_url_prefix": "https://ir-feed.s3.ap-south-1.amazonaws.com/fo-bhavcopy/",
      "resolve_steps": [
        {
          "name": "split_metric",         // "split_compound_metric" type only: metricName carries TWO pieces of identity, split apart before anything else runs
          "kind": "split_compound_metric",
          "value_value": "metricName", "separator": "|", "into": ["instrumentName", "fieldKey"],
          "needs": ["metricName"]
        },
        { "name": "get_json_url", "sql": "SELECT TOP 1 s.s3_key FROM GIS.dbo.fo_instrument_master i JOIN GIS.dbo.fo_bhavcopy_s3_index s ON s.segment = i.segment AND s.ticker_symbol = i.ticker_symbol AND s.expiry_date = i.expiry_date AND s.exchange = i.exchange WHERE i.instrument_name = {{instrumentName}}", "needs": ["instrumentName"], "produces": "metricsJsonUrl" },
        { "name": "resolve_fininstrm_id", "sql": "SELECT TOP 1 fininstrm_id FROM GIS.dbo.fo_instrument_master WHERE instrument_name = {{instrumentName}} ORDER BY first_seen_date ASC", "needs": ["instrumentName"], "produces": "fininstrmId" },  // instrument_name isn't actually unique (~1% of contracts have 2 rows, different fininstrm_id, overlapping history) — ORDER BY makes the pick deterministic instead of leaving it to an unordered TOP 1
        { "name": "fetch_json", "kind": "fetch_json", "url_value": "metricsJsonUrl", "produces": "blob" },
        {
          "name": "extract_value",        // "json_dict_path_value" type only: walks an OBJECT-keyed JSON (not json_metric_value's array-of-named-metrics shape)
          "kind": "json_dict_path_value",
          "json_value": "blob",
          "path": [{ "literal": "contracts" }, { "value": "fininstrmId" }, { "literal": "days" }, { "value": "period" }, { "value": "fieldKey" }],
          "needs": ["blob", "fininstrmId", "period", "fieldKey"],
          "produces": "value"
        }
      ],
      "ui_queries": {
        "list_entities": { "sql": "SELECT DISTINCT ticker_symbol, ticker_symbol FROM GIS.dbo.fo_instrument_master ORDER BY ticker_symbol" },
        "list_json_urls_for_entity": {   // PLURAL — unlike every other "dynamic" entity's singular get_metrics_json_url_for_entity, since one ticker has MANY expiry-scoped blobs
          "sql": "SELECT expiry_date, s3_key FROM GIS.dbo.fo_bhavcopy_s3_index WHERE ticker_symbol = {{entityId}} ORDER BY expiry_date DESC",
          "needs": ["entityId"]
        }
      }
    }
  ]
}
```

## The hard rule: a `{{name}}` is ALWAYS a value, never raw SQL — with ONE validated exception

Every `{{name}}` (double brace) in a `sql` string gets substituted by the resolver itself —
escaped and wrapped in quotes (`escapeSqlLiteral`, the same helper this codebase already uses
everywhere else) — **never** pasted in as raw text. This is what keeps a user-typed entity/metric/
period name from ever being able to inject new SQL, no matter how it's typed. Concretely:

- **Only ever write `{{name}}` where a VALUE belongs** — inside a comparison like
  `sector_name = {{entityName}}`, never as a table or column name itself.
- **Table names are always literal text you write directly** in the `sql` string — never a
  placeholder, in any step, ever.
- **The one exception** — a `"column"`-type metric genuinely has to become a column to `SELECT`,
  not a value to compare. That's handled by a dedicated `"kind": "validate_column"` step (see
  PMS above), never a plain substitution: it checks the candidate against the table's REAL, LIVE
  columns (`fetchRealTableColumns`) FIRST, and only an exact match is ever allowed through. Only
  *after* that validation does it get used, as `{{{tripleBrace}}}` (raw, unquoted — since by then
  it's a confirmed real identifier, not a value). Never write `{{{triple}}}` anywhere a value
  hasn't *just* been validated this way — that's the one way this format can still be made unsafe.
- **`"fetch_json"` fetches a URL, not SQL text, so the injection rule above doesn't directly
  apply to it — but it's a DB-sourced URL, not a table/column name, so the equivalent safety net
  is `metrics_json_url_prefix` (entity-level, checked by both `functions.js` and `taskpane.js`
  before fetching). Always set this on any `"dynamic"`-type entity; it's what stops a wrong or
  unexpected value in that DB column from ever being fetched as if it were trusted.
- **`"json_flat_value"` doesn't touch SQL at all** (it's a plain JS property lookup on an
  already-fetched JSON object) — unlike `validate_column`, it needs no validation step first: a
  property access can't be turned into anything else just by controlling its key name, so
  `key_value` is always safe to resolve however a normal `{{name}}` step already would (e.g.
  Mutual Fund Scheme's own `resolve_metric_key`, a plain query matching a human-readable label
  against `mf_general_name_mapping` — see above).
- **`"multi_source_value"` (IPO) is safe the SAME way `"json_flat_value"` is** — `metricName` is
  only ever used as a JS object-key lookup into `metric_columns` (a static, registry-authored map,
  one per source), never concatenated into SQL. The column name that DOES reach SQL always comes
  from that map's own value, which — like every `source.table`/`source.entity_name_column`/
  `source.where_extra` — is literal text written directly in the registry, never a `{{placeholder}}`
  of any kind. Only `entityName` is ever a substituted, escaped value, exactly like any other step.
- **`"split_compound_metric"` (F&O) never touches SQL either** — it just splits a string on a
  literal separator into named values; whatever comes out of it (`instrumentName`, `fieldKey`) is
  still subject to every rule above once IT reaches a later step (e.g. `instrumentName` is still a
  normal escaped `{{entityName}}`-style value in `get_json_url`'s `sql`, never pasted in raw).
- **`"json_dict_path_value"` (F&O) is safe the SAME way `"json_flat_value"` is** — every `{value: ...}`
  path segment is a plain JS object-key lookup, and every `{literal: ...}` segment is text written
  directly in the registry, never a placeholder. Neither can be turned into anything other than
  "look up this one property," regardless of what a user typed.

## When to update this

- A new entity type is wanted: add a new object to `entity_types`, as whichever of the three
  shapes above fits — rows in a catalog table, fixed columns, or a JSON blob per entity. Each
  `resolve_steps` entry should be ONE simple query (or ONE non-query step, for the `"dynamic"`
  shape, or Mutual Fund Scheme's own `"json_flat_value"`) — if you find yourself wanting a 2-table
  JOIN in a single SQL step, split it into two steps instead (keeps each step batchable and each
  failure point identifiable — see `functions.js`'s own comment on `runEntitySteps` for why).
- A new entity needs a shape genuinely different from all three above (not rows, not fixed
  columns, not a JSON blob with this same sections→metrics→data nesting) — that needs a new step
  `kind` added to `runEntitySteps`/`substituteEntityValues` (and the matching UI logic in
  `taskpane.js`), the same one-time cost `"column"` and `"dynamic"` each already paid once. Flag
  it rather than trying to force an existing shape to fit.
- A table underlying an existing entity type changes shape (a column renamed, a new table added to
  the chain): update that entity's `resolve_steps`/`ui_queries` accordingly.
- There's no automatic drift detection — a wrong table/column name just fails at query time with
  whatever error the backend returns, not a build-time check. Test a real formula/dropdown pick
  after any edit, don't just eyeball the JSON.

## Where this is actually used in code

- `ENTITY_REGISTRY_URL` — the S3 URL constant, in both `functions.js` and `taskpane.js`.
- `functions.js`: `loadEntityRegistry()` (fetch+cache), `runEntitySteps()`/`substituteEntityValues()`
  (the generic step-runner `GIA.ENTITY()` itself calls — branches on a step's `kind` for
  `"validate_column"`, `"fetch_json"`, `"json_metric_value"`, `"json_flat_value"`,
  `"multi_source_value"`, `"split_compound_metric"`, and `"json_dict_path_value"`).
- `taskpane.js`: `getEntityRegistry()` (fetch+cache), `dtFnEnsureEntityGroupsLoaded()` (builds one
  collapsible Formula Picker group per entity type, generically from its own `metric_type` —
  nothing here is hardcoded to "Sector"/"PMS"/"Operational" by name; its `"column"` branch also
  decides there whether to source metrics from a live `ui_queries.list_available_metrics` query or
  the static `available_metrics` array), `dtFnOnMetricChange()`'s `"row-metric"`/`"column-metric"`
  branches, `dtFnLoadPeriodsForEntityColumnMetric()` (the `"column"`-type Period fetch, scoped by
  entity instance rather than metric), `dtFnRenderMetricModalItems()` (the Line Item popup's
  generic grey-header grouping by `sectionLabel`, regardless of which `metric_type` an item came
  from), `dtFnLoadDynamicJson()`/`dtFnBuildDynamicMetricItems()`/`dtFnLoadDynamicMetricItems()`
  (fetch + parse one company's own JSON into metric items), `dtFnOnMetricChange()`'s
  `"dynamic-entity"` branch and `#fnDynamicMetricField`'s own wiring (the `"dynamic"`-type
  company→metric→period flow, metric picked in its own field once the company is already named by
  the Line Item), `dtFnLoadDynamicJsonList()`/`dtFnBuildFlatFieldMetricItems()` (F&O's own
  variant — fetches EVERY expiry blob for a ticker, not just one, and builds items from a FIXED
  field list applied to each object-keyed contract, rather than walking a named-metrics array).
