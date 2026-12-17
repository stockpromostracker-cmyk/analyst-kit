# Data sources for Analyst Kit (Team)

Every figure the add-in needs goes through one function, `AKData.get(path, params)` in `providers.js`. A data source answers a small set of **paths**. Each path receives text parameters and must return the JSON below, or throw `AKCore.NA("reason")`; the cell then shows `#N/A` with that reason. Never return 0 for a missing figure.

Nothing else in the add-in knows where data comes from. To add a source, answer the paths you can; the rest stay `#N/A` with a plain reason.

## Choosing a source (Excel pane: Data, Data source)

| Source | State | What it needs |
|---|---|---|
| None | default | nothing; data functions show "no data source chosen" |
| FX from the ECB | works | nothing (free ECB reference rates, called from the browser) |
| MCP server | works with a mapping | https address, optional token, a JSON mapping per path |
| FactSet API | skeleton | user name and API key are stored; the adapter is not written |

Settings are kept in the browser storage of the PC (key `ak.settings`), never in the workbook.

## Dates

`date`, `start` and `end` arrive as the user wrote them: `"2026-06-30"`, `"30 Jun 2026"`, an Excel serial such as `46203`, `"today"`, `"-1y"`, `"2026Q2"` (last day of the quarter) or `"report 2026Q3"` (publication day). `AKData.parseDate(text, periods)` turns them into ISO dates the same way everywhere; in an MCP mapping write `"{date:iso}"` to get the ISO date. A missing date means "latest".

## Paths

Amounts are in millions (`_m`) unless the unit has a slash (SEK per share). Periods are `2026` or `2026Q3` (calendar quarter of the period end).

| Path | Params | Returns (fields the kit reads) | Used by |
|---|---|---|---|
| `co` | `q` name, ticker (ENEA-SE), ISIN | `{id, name, country, ids: {isin, ticker, lei, orgnr, …}}` | AK.CO, main ticker |
| `price` | `co`, `date` | `{company, value, date, currency}` | AK.PRICE |
| `hist` | `co`, `start`, `end` | `{company, currency, bars: [[iso date, close], …]}` oldest first | AK.HIST |
| `bars` | `co`, `start`, `end` | `{company, currency, bars: [[iso date, close, volume], …], shares_m}` | market functions |
| `fx` | `from`, `to`, `date` | `{from, to, rate, date}`: 1 `from` buys `rate` `to` | AK.FX (ECB by default) |
| `mcap` | `co`, `ccy`, `date` | `{company, value_m, ccy, date, shares_m, price}` | AK.MCAP |
| `shares` | `co`, `date` | `{company, shares, date, kind, url}` (`shares` in units) | AK.SHARES |
| `num` | `co`, `item` | `{company, item, annual: [row], quarterly: [row]}`; row = `{period, period_end, value_m, first_reported_m, restated, currency or unit, source, page, report_date, status, note}` with single quarters (not year to date) | AK.NUM, AK.SOURCE, Data tab |
| `periods` | `co` | `{company, fye, quarters: {"2026Q3": {end, report, url}}, years: {"2025": {end, report, url}}, last_q, last_y}` | AK.PERIODS, LABEL, PERIODEND, REPORTDATE, Timeline, Check |
| `turnover` | `co`, `days`, `what`, `date` | `{company, value, currency, days, from, to}` | AK.VOLUME |
| `return` | `co`, `start`, `end`, `against` | `{company, value, start, end, price0, price1}` (value 0.054 = 5.4%) | AK.RETURN |
| `beta` | `co`, `against`, `years`, `date` | `{company, index, value, weeks, r2}` | AK.BETA |
| `multiple` | `co`, `kind`, `date`, `netdebt` | `{company, value, …}` | AK.MULTIPLE |
| `reaction` | `co`, `n`, `against` | `{company, index, rows: [{period, report, day, move, index, excess, next, after5}]}` | AK.REACTION |
| `shorts` | `co`, `date` | `{company, value, date, basis}` (0.006 = 0.6% of shares) | AK.SHORTS |
| `insiders` | `co`, `months` | `{company, value, months, currency, rows: [{date, person, role, shares, price, value_m}]}` | AK.INSIDERS |
| `funds` | `co`, `n` | `{company, quarter, date, total_m, pct, rows: [{manager, shares_m, pct, change_m}]}` | AK.FUNDS |
| `audit` | `fn`, `co`, `item`, `period`, … | `{company, what, value, unit, status_text, steps: [{name, value, unit, fields: [{k, v, link}]}], checks, calc, origin}` | Audit, "Where it comes from" (optional) |

Example (`price`): `{"company": "Enea", "value": 74.1, "date": "2026-06-30", "currency": "SEK"}`.

## MCP mapping

The mapping in Data source is JSON: one entry per path.

```json
{
  "price": { "tool": "get_price", "args": { "ticker": "{co}", "date": "{date:iso}" },
             "out": { "value": "close", "date": "date", "currency": "currency" } },
  "hist":  { "tool": "price_history", "args": { "ticker": "{co}", "from": "{start:iso}", "to": "{end:iso}" },
             "out": { "bars": { "each": "rows", "row": ["date", "close"] } } }
}
```

- `args`: `"{co}"` is replaced by the parameter; an argument whose parameter is empty is left out. `"{date:iso}"` is the date read the kit's way. Fixed values are passed as written.
- The tool's answer is `structuredContent`, or the text content read as JSON. `result` (optional) picks a part of it first: `"data.0"`.
- `out` builds the path's JSON: `"key": "dot.path"` copies a field; `{"each": "list", "row": ["a", "b"]}` turns a list of objects into rows. Without `out` the answer must already have the path's shape.
- The server must allow calls from the add-in's origin (CORS, including the `Mcp-Session-Id` header). Transport: Streamable HTTP, JSON-RPC `initialize`, `tools/call`. A token goes as `Authorization: Bearer`.
- Data, Data source, Test lists the server's tools and the main paths not mapped yet.

## FactSet

`providers.js` has an empty table `FACTSET = { path: async (params, cfg) => shape }`. Add one function per path from FactSet's API documentation, using `cfg.user` and `cfg.key`, and test each with a real key. Two things to check first: that the FactSet endpoints allow calls from a browser (CORS), and how the key may be stored on a shared PC. If CORS is refused, the alternative is an MCP server in front of FactSet, mapped as above.

## Word links

What Excel sends to Word is kept in the browser storage of the add-in's origin on the PC (`ak.items.*`, chart pictures as base64). Word reads it from there, so Excel and Word must run on the same PC and share that storage. Forms: Word table, picture, text. Tabbed text, Excel object and Word chart needed a server and are left out.
