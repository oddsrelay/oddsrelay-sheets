# OddsRelay for Google Sheets

Formulas that bring data from the [OddsRelay API](https://oddsrelay.io/docs) into a Google Sheet: matched boards,
sport keys and bookmaker keys. The API serves bookmaker odds for the UK & Ireland and 20 more regions; these
formulas read the matched boards, which cover UK and Irish bookmakers beside exchange lay prices. A menu action fills
in the closing odds of bets you have typed. Each person keeps their own API key in their own Apps Script settings,
never in the spreadsheet.

Tested in Google Sheets: the formulas, the sidebar and the token cap on 9 Oct 2026; the refresh box and Fill in closing
odds on 24 and 25 Dec 2026, on recorded replies. If something misbehaves, please report it in this repository's issues.

## Install

### Copy the script into your spreadsheet

1. Open the spreadsheet, then **Extensions > Apps Script**.
2. Rename the project (top left) to **OddsRelay**. The menu takes the project's name.
3. Open **Project Settings** (the gear) and tick **Show "appsscript.json" manifest file in editor**.
4. Back in the **Editor**, replace the contents of `appsscript.json` with [`src/appsscript.json`](src/appsscript.json).
5. Replace the contents of `Code.gs` with [`src/Code.gs`](src/Code.gs).
6. Add a script file (**+ > Script**) named `Logic` and paste in [`src/Logic.js`](src/Logic.js).
7. Add an HTML file (**+ > HTML**) named `Sidebar` and paste in [`src/Sidebar.html`](src/Sidebar.html).
8. Save, reload the spreadsheet, then choose **Extensions > OddsRelay > Set API key**.

The first time, Google asks you to authorise the script for the three permissions listed under
[Permissions](#permissions). The copy is your own unpublished script, so Google may say it has not verified the app:
choose **Advanced**, then go on to OddsRelay.

### Or copy the template

A [template spreadsheet](https://docs.google.com/spreadsheets/d/1mTlpfDzyQO6CRlqke6uXvGOsv3145VXWSV8vq63kOd4/copy)
with the script already in it skips the steps above: open the link and choose **Make a copy**. The copy and its
script are yours, and the first run asks for the same permissions.

## Get a key

Sign up at [app.oddsrelay.io/signup](https://app.oddsrelay.io/signup) and copy your key from the dashboard.
Free gives you 50,000 tokens for 14 days from sign-up, with no card, then no tokens until you choose a plan, on the same key. [Plans and token prices](https://oddsrelay.io/pricing).
Paid plans are for personal use. Any business, even one using the data only in-house, and any product that serves
other people runs on Enterprise; a business can try the data on Free first.

## Your API key

In the spreadsheet, choose **Extensions > OddsRelay > Set API key**, paste it and press **Save key**. The add-on checks the
key with one call to `/v2/usage`, which costs no tokens, and does not save a key the API refuses. A browser key is
tied to one website and cannot be used here, so save a server key.

The key is kept in your Apps Script user properties for this script, which only your Google account can read. It is
never written to a cell, the document or a log, it travels only in the `Authorization` header, and the sidebar does
not show it again. **Clear key** removes it, and the notes of which [refresh boxes](#a-refresh-box) have been used.

## Formulas

| Formula | Route | Returns |
|---|---|---|
| `=ODDSRELAY_ODDS(type, sports, bookmakers, exchanges, markets, max_tokens, refresh)` | `GET /v2/odds/{type}` | A matched board, one row per back or lay offer |
| `=ODDSRELAY_COST(type, sports, bookmakers, exchanges, markets)` | the same, with `quote=true` | What that board would cost, in tokens. Asking is free |
| `=ODDSRELAY_SPORTS(region)` | `GET /v2/sports` | Sport and competition keys, and the market keys each one carries |
| `=ODDSRELAY_BOOKMAKERS(region)` | `GET /v2/bookmakers` | Bookmaker and exchange keys |

Each formula returns a table with a header row, which fills the empty cells below and to its right.

`ODDSRELAY_ODDS` always reads the UK & Ireland (`region=uk`), the one region the matched boards are served for.
`region` on the two list formulas is optional: leave it out for the UK & Ireland, or give one code such as `"us"`
to list another region's keys. There is no formula for raw odds, which is what the other regions carry, yet.

`type` is `standard`, `2up`, `dutching`, `each-way`, `extra-place` or `bog`. The four filters take keys from
`ODDSRELAY_SPORTS` and `ODDSRELAY_BOOKMAKERS`, comma-separated in one string or as a range of cells. Leave a filter
blank (`""`) to skip it. With `markets` blank, `standard` and `dutching` charge for every market, so name the ones you
want. `soccer` is the API's key for football.

```
=ODDSRELAY_ODDS("standard", "soccer_english_premier_league", "bet365,ladbrokes", "betfair_exchange", "h2h")
=ODDSRELAY_ODDS("each-way", "horse_racing", A2:A6)
=ODDSRELAY_ODDS("bog", "horse_racing", "", "", "", B1)
```

The last example takes its token cap from cell B1. In locales that write decimals with a comma, Sheets separates arguments with `;` instead.

A board's columns:

| Column | Holds |
|---|---|
| Commence time | The start time as the API sends it: ISO 8601, in UTC |
| Sport, Event | The competition's title; the two sides, or the course for racing |
| Market, Outcome, Line | The market key, the selection, and the line where the market has one |
| Side | `back` or `lay`; for the `each-way` and `extra-place` boards, `lay win` and `lay place` |
| Venue | The bookmaker or exchange key |
| Price, Available | The decimal price; for lay rows, the amount the exchange shows at that price |
| Places, Place fraction | Each-way terms, where the board has them |
| Dutch id | On `dutching`, the legs of one dutch share it |
| Link, Event id | A link to the event on the bookmaker's or exchange's site; the API's event id |

The rows are the API's data as sent. The add-on adds no calculations of its own.

### A refresh box

Without its last argument a formula loads as soon as it is typed, and again when its arguments change. Point `refresh` at
a cell with a tick box (**Insert > Checkbox**) and nothing is fetched until somebody ticks it:

```
=ODDSRELAY_ODDS("each-way", "horse_racing", A2:A6, "", "", 500, B1)
```

- Unticked, the table says `Off`. One tick is one load. To refresh, untick the box and tick it again.
- A first row comes above the headings: the state (`Off`, `Loaded` or `Problem`), when it was read (UTC), the tokens it
  cost, the tokens left, and a note.
- Changing a filter fetches nothing. The rows already loaded stay, and the note says that the filters have changed.
- There is no `Link` column. Two are added: when the bookmaker was last read (UTC), and the sport key.
- The rows are kept for six hours at most, less when Google needs the room. After that the note asks for a new tick.

## Closing odds

**Extensions > OddsRelay > Fill in closing odds** works on a table of bets on the open sheet, with these headings in one
row: Date, Competition, Match, Market, Pick, Bookmaker, First price, Closing price, Average close, Bookmakers, Note.

- It reads `GET /v2/historical/closing`, one page of 50 tokens at a time, until every bet is found and for at most seven
  pages a day. It says what it will use and what you have left before anything is spent.
- For each bet it writes the bookmaker's first price of the day, its closing price, the average closing price and how
  many bookmakers that average covers. They are plain values, so they stay. A row with a closing price is left alone.
- It covers 17 football competitions, the NFL, the NBA and the NHL, and the markets Match winner, Over/under and Both teams to
  score. A day is ready by mid-morning the day after. The Note column says why a bet could not be matched.
- What is sent is the days, the competitions and the markets. The bets stay in your spreadsheet.

It is a menu action and not a formula because it asks before it spends, and writes values that stay.

## Tokens

- Every `ODDSRELAY_ODDS` call is quoted first (`quote=true`, which costs no tokens). When the quote is above the
  cap, the cell shows the cost and nothing is fetched. The default cap is small; `max_tokens` sets your own.
- `ODDSRELAY_SPORTS` and `ODDSRELAY_BOOKMAKERS` cost no tokens.
- `ODDSRELAY_COST` costs no tokens either.
- Replies are kept in Apps Script's cache, filed under a hash that includes your key, so each key sees only its own
  results: about a minute for a plain formula, six hours at most for one with a refresh box. A sheet that recalculates
  does not pay twice for the same call.
- A formula without a refresh box runs again when its arguments change. **Extensions > OddsRelay > Refresh formulas on
  this sheet** re-runs every OddsRelay formula on the sheet, and each one the cache does not answer is a new call.

## When a call fails

The cell shows `#ERROR!`; hover over it for the reason. `IFERROR` works on these cells.

| The cell says | What to do |
|---|---|
| no API key saved | Save one: **Extensions > OddsRelay > Set API key** |
| the API refused this key (with the API's code) | Check the key, then save it again |
| this call would cost ... tokens, above the cap of ... | Narrow the filters, or raise `max_tokens` |
| rate limited. Try again in ... seconds | Wait, then refresh. The add-on waits out one short pause by itself |
| (refresh box) Problem, with a reason in the first row | Do what it says, then untick the box and tick it again |
| anything else | The API's code and message, with its request id to quote when you contact us |

No message carries your key.

## Sharing a spreadsheet

Google gives formulas the **spreadsheet owner's** saved key, whoever is editing (custom functions can read only the
owner's user properties). So:

- Anyone who can edit a spreadsheet you own can make calls on your key and spend its tokens.
- With the copied script, an editor can also change the script, and so could read your key.
- An editor's own saved key is not used by formulas in a spreadsheet they do not own.

Share view-only, or clear your key before you share. A copy someone makes of your spreadsheet has its own script and
no key until they save theirs.

## Permissions

| Scope | Why |
|---|---|
| `script.external_request` | Calls to `https://api.oddsrelay.io/`, the only address the manifest allows |
| `spreadsheets.currentonly` | In this spreadsheet only: Refresh formulas re-enters its own formulas, and Fill in closing odds reads your bets and writes beside them |
| `script.container.ui` | The menu, the sidebar and the box that asks before tokens are spent |

The add-on sends nothing anywhere else, and keeps nothing but your key, a note of each refresh box that has been used, and
the replies in the cache.

## Develop

`src/` holds the four Apps Script files. `Logic.js` makes no Google calls. `test/sheets.test.js` runs it together
with `Code.gs` in Node, with Google's services stubbed, on examples from the API description. Node 22 or later, no
dependencies:

```sh
node --test test/sheets.test.js
```

With clasp, use `src/` as the root directory (not tried yet).

## More from OddsRelay

- [oddsrelay-python](https://github.com/oddsrelay/oddsrelay-python): the Python client, `pip install oddsrelay`
- [oddsrelay-js](https://github.com/oddsrelay/oddsrelay-js): the JavaScript and TypeScript client, `npm install oddsrelay`
- [oddsrelay-r](https://github.com/oddsrelay/oddsrelay-r): the R client
- [oddsrelay-mcp](https://github.com/oddsrelay/oddsrelay-mcp): an MCP server that gives Claude, Cursor and other AI assistants read access, with a token cap
- [examples](https://github.com/oddsrelay/examples): short programs to copy, one folder each
- [Libraries and tools](https://oddsrelay.io/docs/libraries), the [docs](https://oddsrelay.io/docs), the [API reference](https://oddsrelay.io/docs/reference) and the [OpenAPI file](https://api.oddsrelay.io/v2/openapi.json)
- Contact: hello@oddsrelay.io

## License

MIT
