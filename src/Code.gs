// OddsRelay for Google Sheets: the menu, the key sidebar, HTTP, and the sheet formulas.
// The helpers it calls (names ending in "_" without a Google service) are in Logic.js.
//
// The key: each user's own, in that user's Apps Script user properties, set in the sidebar. It goes only into the
// Authorization header. It is never written to a cell, the document, script properties, a log or a message.

const KEY_PROPERTY = 'ODDSRELAY_KEY';
const CACHE_SECONDS = 60;
const KEEP_SECONDS = 21600; // what a refresh box loaded; six hours is the longest CacheService keeps anything
const KEEP_CHUNK = 90000; // CacheService keeps at most 100 KB under one name
const MAX_RETRY_WAIT_S = 5; // a formula has 30 seconds in all, so only a short Retry-After is waited out
const SPORTS_BUDGET_MS = 20000;
const CLOSING_PAGES = 7; // the most pages read for one day (24 October 2026, five leagues, held seven); each is priced on its own
const SURE_MATCH = 10; // a match with fewer bookmakers may be a stray copy of the real one, so the next page is read too
const CLOSING_BUDGET_MS = 240000; // a menu action has six minutes: no page is started after four,
const FETCH_TIMEOUT_S = 110; // and none is waited for longer than this, so what was read is always written

function onOpen() {
  // Runs before the add-on is authorised in this file: only the menu calls are allowed here.
  SpreadsheetApp.getUi().createAddonMenu()
    .addItem('Set API key', 'showSidebar')
    .addItem('Refresh formulas on this sheet', 'refreshFormulas')
    .addItem('Fill in closing odds', 'fillClosingOdds')
    .addToUi();
}

function onInstall(e) {
  onOpen(e);
}

function showSidebar() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('OddsRelay'));
}

/** Sidebar: checks the key with GET /v2/usage (no tokens), then keeps it in this user's properties. */
function saveKey(value) {
  const key = String(cell_(value)).trim();
  if (!validKey_(key)) return 'That does not look like a key. Paste it again, with no spaces or line breaks.';
  let status;
  let text = '';
  try {
    const res = fetch_(API_BASE + '/v2/usage', key);
    status = res.getResponseCode();
    text = bodyText_(res);
  } catch (e) {
    status = 0;
  }
  // 401: not a working key. 403 on this route: a browser key, which cannot be used from Sheets.
  if (status === 401 || status === 403) return 'Key not saved. ' + redact_(errorMessage_(status, text), key);
  PropertiesService.getUserProperties().setProperty(KEY_PROPERTY, key);
  if (status === 200) return 'Key saved. The API accepted it.';
  if (status === 0) return 'Key saved, but the API could not be reached to check it.';
  return 'Key saved, but the check did not finish. ' + redact_(errorMessage_(status, text), key);
}

function clearKey() {
  PropertiesService.getUserProperties().deleteAllProperties(); // the key, and the notes of which refresh boxes were used
  return 'Key cleared.';
}

/** Sidebar: whether a key is saved. Never any part of the key itself. */
function keyStatus() {
  return readKey_() ? 'A key is saved.' : 'No key saved yet.';
}

/** Menu: re-enters every OddsRelay formula on the active sheet so Sheets runs it again. */
function refreshFormulas() {
  const range = SpreadsheetApp.getActiveSheet().getDataRange();
  const found = [];
  range.getFormulas().forEach(function (row, r) {
    row.forEach(function (formula, c) {
      if (/ODDSRELAY_/i.test(formula)) found.push({ cell: range.getCell(r + 1, c + 1), formula: formula });
    });
  });
  // Every cell cleared is written back, even when a later clear (a protected cell, say) or the flush throws.
  const cleared = [];
  try {
    found.forEach(function (f) { f.cell.clearContent(); cleared.push(f); });
    SpreadsheetApp.flush();
  } finally {
    cleared.forEach(function (f) { f.cell.setFormula(f.formula); });
  }
}

/**
 * Menu: fills in the closing odds of each bet in the closing odds tracker, as plain values that stay. It says what it
 * will use and waits for OK. What is sent is the day, the competitions and the markets: the bets stay in the sheet.
 * A menu action, not a formula: a football Saturday takes longer than the 30 seconds a formula has.
 */
function fillClosingOdds() {
  const ui = SpreadsheetApp.getUi();
  try {
    const message = fillClosing_(function (text) {
      return ui.alert('Fill in closing odds', text, ui.ButtonSet.OK_CANCEL) === ui.Button.OK;
    });
    if (message) ui.alert('Fill in closing odds', message, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Fill in closing odds', plain_(e), ui.ButtonSet.OK);
  }
}

/** The work of fillClosingOdds. `agree` is asked once, before anything is spent. Returns what to say, if anything. */
function fillClosing_(agree) {
  const started = Date.now();
  const key = readKey_();
  const book = SpreadsheetApp.getActive();
  const sheet = SpreadsheetApp.getActiveSheet();
  const zone = book.getSpreadsheetTimeZone();
  const values = sheet.getDataRange().getValues();
  const table = betTable_(values);
  if (!table) return 'Open the tab with your bets, then choose Fill in closing odds again.';
  function put(row, cells) {
    Object.keys(cells).forEach(function (h) { sheet.getRange(row + 1, table.col[h] + 1).setValue(cells[h]); });
  }
  const bets = readBets_(values, table, zone, put);
  if (!bets.length) return 'Nothing to fill in. Type a bet, or see the Note beside it.';

  // One call takes a day and up to 20 sport keys, so the bets of one day share it.
  const calls = [];
  bets.forEach(function (bet) {
    let call = calls.filter(function (c) {
      return c.day === bet.day && distinct_(c.sports.concat(bet.sports)).length <= MAX_SPORTS;
    })[0];
    if (!call) calls.push(call = { day: bet.day, sports: [], markets: [], bets: [] });
    call.sports = distinct_(call.sports.concat(bet.sports));
    call.markets = distinct_(call.markets.concat(BET_MARKETS[bet.market]));
    call.bets.push(bet);
  });
  function url(call, more) {
    return buildUrl_('/v2/historical/closing', Object.assign({ region: 'uk', date: call.day, sports: call.sports.join(','),
      markets: call.markets.join(','), bookmakersOnly: 'true' }, more));
  }
  if (!key) throw new Error('OddsRelay: no API key saved. Open Extensions > OddsRelay > Set API key.');
  const quote = JSON.parse(request_(url(calls[0], { quote: 'true' }), key).text);
  if (typeof quote.cost !== 'number') throw new Error(quoteRefusal_(quote, 0));
  const days = distinct_(calls.map(function (c) { return c.day; })).length;
  const least = calls.length * quote.cost;
  if (!agree(count_(bets.length, 'bet') + ' to fill in, from ' + count_(days, 'day') + '. This uses ' + thousands_(least) + ' to ' +
    thousands_(least * CLOSING_PAGES) + ' tokens. ' + left_('You have ', quote.remaining))) return '';

  const keys = {};
  bookmakerRows_(JSON.parse(request_(buildUrl_('/v2/bookmakers', { region: 'uk' }), key).text)).forEach(function (b) {
    keys[String(b[0]).toLowerCase()] = keys[String(b[1]).toLowerCase()] = b[0];
  });
  bets.forEach(function (bet) { bet.bookmaker = bet.named && (keys[bet.named.toLowerCase()] || bet.named); });
  function start(iso) { return Utilities.formatDate(new Date(iso), zone, 'HH:mm'); }
  let spent = 0;
  let left = quote.remaining;
  let filled = 0;
  let stopped = '';
  function own(bet) { // the matches of the bet's own competition
    return function (ev) { return bet.sports.some(function (k) { return ev.sport_key.indexOf(k) === 0; }); };
  }
  calls.forEach(function (call) {
    const seen = []; // every match read, without its prices: what the Note of a bet that is on no page has to offer
    let cursor = null;
    for (let page = 0; page < CLOSING_PAGES && !stopped && call.bets.some(function (bet) { return !(bet.size >= SURE_MATCH); }); page++) {
      if (Date.now() - started > CLOSING_BUDGET_MS) {
        stopped = 'Not reached yet. Choose Fill in closing odds again.';
        break;
      }
      book.toast('Reading the closing odds of ' + Utilities.formatDate(new Date(call.day + 'T12:00:00Z'), zone, 'd MMM yyyy') +
        '. This can take a minute.', 'OddsRelay', 60);
      let reply;
      try {
        reply = request_(url(call, cursor ? { cursor: cursor } : {}), key);
      } catch (e) {
        stopped = plain_(e);
        break;
      }
      spent += Number(headerValue_(reply.headers, 'X-Tokens-Cost')) || 0;
      left = headerValue_(reply.headers, 'X-Tokens-Remaining') || left;
      const body = JSON.parse(reply.text);
      const events = (body.data || []).filter(function (ev) { return ev.home_team && !NOT_REAL.test(ev.sport_key); });
      events.forEach(function (ev) {
        seen.push({ sport_key: ev.sport_key, home_team: ev.home_team, away_team: ev.away_team, bookmakers: { length: (ev.bookmakers || []).length } });
      });
      call.bets.forEach(function (bet) {
        const found = closingCells_(events.filter(own(bet)), bet, start);
        if (found.cells && !(bet.size >= found.size)) Object.assign(bet, found);
      });
      cursor = body.meta && body.meta.next_cursor;
      if (!cursor) break;
    }
    call.bets.forEach(function (bet) {
      const its = seen.filter(own(bet));
      put(bet.row, bet.cells || { note: stopped || (its.length ? findMatch_(its, bet.match).note :
        'No closing odds for that day yet, or none in that competition. A day is ready by mid-morning the day after.') });
      if (bet.cells && 'closing price' in bet.cells) filled++;
    });
    SpreadsheetApp.flush();
  });
  const summary = (filled === bets.length ? count_(filled, 'bet') : filled + ' of ' + count_(bets.length, 'bet')) + ' filled in for ' +
    thousands_(spent) + ' tokens. ' + left_('', left) + (filled === bets.length ? '' : ' See Note for the rest.');
  values.slice(0, table.row).forEach(function (cells, r) {
    cells.forEach(function (v, c) {
      if (/^Last run:/.test(v)) {
        sheet.getRange(r + 1, c + 1).setValue('Last run: ' + Utilities.formatDate(new Date(), zone, 'd MMM yyyy') + ', ' +
          start(new Date().toISOString()) + '. ' + summary);
      }
    });
  });
  book.toast(summary, 'OddsRelay', 10);
  return '';
}

/** The rows still to fill in. A row that cannot be asked for gets its reason in Note, and costs nothing. */
function readBets_(values, table, zone, put) {
  const today = Utilities.formatDate(new Date(), zone, 'yyyy-MM-dd');
  const bets = [];
  for (let row = table.row + 1; row < values.length; row++) {
    const text = function (h) { return String(cell_(values[row][table.col[h]])).trim(); };
    const asked = [text('bookmaker'), ''].some(function (b) { return text('note').indexOf(noPrice_(b, text('pick'))) >= 0; });
    if (!text('match') || text('closing price') || asked) continue;
    const date = values[row][table.col.date];
    const isDate = Object.prototype.toString.call(date) === '[object Date]';
    const day = isDate ? Utilities.formatDate(date, zone, 'yyyy-MM-dd') : '';
    const sports = COMPETITIONS[text('competition')];
    if (!isDate) put(row, { note: 'Type the date like this: 19/12/2026.' });
    else if (day >= today) put(row, { note: 'Closing odds are ready by mid-morning the day after the match.' });
    else if (!sports) put(row, { note: 'Choose a Competition from the list.' });
    else if (!BET_MARKETS[text('market')]) put(row, { note: 'Choose a Market from the list.' });
    else {
      bets.push({ row: row, day: day, sports: sports, match: text('match'), market: text('market'), pick: text('pick'),
        named: text('bookmaker') });
    }
  }
  return bets;
}

/** An error's text for a person: no add-on name, code word or request number, and one plain line when tokens run out. */
function plain_(e) {
  const text = String(e && e.message ? e.message : e).replace(/^OddsRelay: /, '').replace(/^[a-z_]+: /, '')
    .replace(/ \(request [^)]*\)$/, '');
  const short = /costs ([\d,]+) tokens and your account has ([\d,]+) left/.exec(text);
  if (short) {
    return 'This needs ' + short[1] + ' tokens and you have ' + short[2] + ' left. Ask for less, or ' + (/upgrade your plan/.test(text) ?
      'choose a plan at app.oddsrelay.io/billing: it works on this key at once.' : 'talk to us at oddsrelay.io/contact.');
  }
  return text.charAt(0).toUpperCase() + text.slice(1);
}

/**
 * A matched board as rows, one row per back or lay offer, with a header row.
 * Each call is quoted first (a quote costs no tokens) and refused when the quote is above max_tokens.
 *
 * @param {string} type Board: standard, 2up, dutching, each-way, extra-place or bog.
 * @param {string} sports Sport keys or prefixes, comma-separated or a range (see ODDSRELAY_SPORTS).
 * @param {string} bookmakers Bookmaker keys, comma-separated or a range (see ODDSRELAY_BOOKMAKERS).
 * @param {string} exchanges Exchange keys, comma-separated or a range.
 * @param {string} markets Market keys such as h2h, comma-separated or a range.
 * @param {number} max_tokens Refuse the call when it would cost more tokens than this. Blank for the default.
 * @param {boolean} refresh Optional: a cell with a tick box. Ticked loads once; untick and tick again to refresh.
 * @return Rows with a header. With a refresh cell, a first row says when it was read, its cost and the tokens left.
 * @customfunction
 */
function ODDSRELAY_ODDS(type, sports, bookmakers, exchanges, markets, max_tokens, refresh) {
  function ask() {
    const req = boardRequest_(type, { sports: sports, bookmakers: bookmakers, exchanges: exchanges, markets: markets });
    return { path: req.path, params: req.params, cap: maxTokensParam_(max_tokens) };
  }
  if (cell_(refresh) !== '') return ticked_(refresh, ask);
  const req = ask();
  return boardRows_(getJson_(req.path, req.params, req.cap));
}

/**
 * What a matched board would cost in tokens with these filters. Asking costs nothing.
 *
 * @param {string} type Board: standard, 2up, dutching, each-way, extra-place or bog.
 * @param {string} sports Sport keys or prefixes, comma-separated or a range (see ODDSRELAY_SPORTS).
 * @param {string} bookmakers Bookmaker keys, comma-separated or a range (see ODDSRELAY_BOOKMAKERS).
 * @param {string} exchanges Exchange keys, comma-separated or a range.
 * @param {string} markets Market keys such as h2h, comma-separated or a range.
 * @return A number of tokens.
 * @customfunction
 */
function ODDSRELAY_COST(type, sports, bookmakers, exchanges, markets) {
  const req = boardRequest_(type, { sports: sports, bookmakers: bookmakers, exchanges: exchanges, markets: markets });
  return getJson_(req.path, Object.assign(req.params, { quote: 'true' }), null).cost;
}

/**
 * Sport and competition keys, and the market keys each one carries.
 *
 * @param {string} region Optional region code such as us. Blank for the UK & Ireland.
 * @return Rows with a header.
 * @customfunction
 */
function ODDSRELAY_SPORTS(region) {
  const query = regionParam_(region);
  const rows = [SPORTS_HEADER];
  const deadline = Date.now() + SPORTS_BUDGET_MS;
  let cursor = null;
  do {
    const body = getJson_('/v2/sports', cursor ? { region: query.region, cursor: cursor } : query, null);
    Array.prototype.push.apply(rows, sportsRows_(body));
    cursor = body.meta && body.meta.next_cursor;
  } while (cursor && Date.now() < deadline);
  if (cursor) rows.push(['More rows not shown', '', '', '', '', '']);
  return rows;
}

/**
 * Bookmaker and exchange keys, for the bookmakers and exchanges arguments of ODDSRELAY_ODDS.
 *
 * @param {string} region Optional region code such as us. Blank for the UK & Ireland, the region ODDSRELAY_ODDS reads.
 * @return Rows with a header.
 * @customfunction
 */
function ODDSRELAY_BOOKMAKERS(region) {
  return [BOOKMAKERS_HEADER].concat(bookmakerRows_(getJson_('/v2/bookmakers', regionParam_(region), null)));
}

// In a formula this is the spreadsheet owner's key: Google gives custom functions the owner's user properties.
function readKey_() {
  return PropertiesService.getUserProperties().getProperty(KEY_PROPERTY) || '';
}

/**
 * A board for a formula with a refresh box: a status row, then the table. Unticked, nothing is asked for. Ticked, the
 * board is loaded once and kept for this cell until the box is unticked, so editing a filter, recalculating or
 * reopening the spreadsheet spends nothing more. One tick buys one load: when Google has dropped what was kept, the
 * status row asks for a new tick. A failure is said in the status row, not as #ERROR!.
 */
function ticked_(refresh, ask) {
  try {
    const key = readKey_();
    const cell = SpreadsheetApp.getActiveRange(); // in a formula: the cell it sits in
    const slot = cacheId_([key, SpreadsheetApp.getActive().getId(), cell.getSheet().getSheetId(), cell.getA1Notation()]);
    const spent = PropertiesService.getUserProperties(); // which ticks have had their load: this outlives the cache
    if (refresh === false) {
      CacheService.getScriptCache().remove(slot);
      spent.deleteProperty(slot);
      return [statusRow_('Off')];
    }
    const req = ask();
    const url = buildUrl_(req.path, req.params);
    const kept = readKept_(slot);
    if (kept && kept.refresh === refresh) {
      if (kept.url !== url) kept.rows[0][4] = FILTERS_CHANGED;
      return kept.rows;
    }
    if (spent.getProperty(slot) === String(refresh)) throw new Error(KEPT_NO_LONGER);
    spent.setProperty(slot, String(refresh));
    let reply;
    try {
      reply = quotedReply_(key, req.path, req.params, req.cap);
    } catch (e) {
      spent.deleteProperty(slot);
      throw e;
    }
    const left = headerValue_(reply.headers, 'X-Tokens-Remaining');
    const status = statusRow_('Loaded', new Date().toISOString().replace(/\.\d+Z$/, 'Z'),
      Number(headerValue_(reply.headers, 'X-Tokens-Cost')), isNaN(left) ? left : Number(left));
    const rows = [status].concat(sheetRows_(JSON.parse(reply.text)));
    keep_(slot, { refresh: refresh, url: url, rows: rows });
    return rows;
  } catch (e) {
    return [statusRow_('Problem', '', '', '', plain_(e))];
  }
}

/** Keeps a value in the script cache for as long as Google allows, gzipped and in pieces that fit it. */
function keep_(id, value) {
  const text = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(value))).getBytes());
  const parts = {};
  let n = 0;
  for (; n * KEEP_CHUNK < text.length; n++) parts[id + n] = text.slice(n * KEEP_CHUNK, (n + 1) * KEEP_CHUNK);
  parts[id] = String(n);
  try {
    CacheService.getScriptCache().putAll(parts, KEEP_SECONDS);
  } catch (e) {
    // Best effort, as in getJson_: what is not kept needs a new tick the next time the formula runs.
  }
}

/** What keep_ stored, or null when any piece of it has gone. */
function readKept_(id) {
  const cache = CacheService.getScriptCache();
  const count = Number(cache.get(id));
  let text = '';
  for (let i = 0; i < count; i++) {
    const part = cache.get(id + i);
    if (!part) return null;
    text += part;
  }
  if (!text) return null;
  return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(text), 'application/x-gzip'))
    .getDataAsString('UTF-8'));
}

// The script cache is shared by everyone using the add-on, so entries are named by a hash that includes the key:
// each key sees only its own results, and the key itself is never stored.
function cacheId_(parts) {
  return 'or1:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    parts.join(' '), Utilities.Charset.UTF_8));
}

/** One paid GET: refused without a key, with a key in an argument, or when a free quote is above the cap. */
function quotedReply_(key, path, params, cap) {
  if (!key) throw new Error('OddsRelay: no API key saved. Open Extensions > OddsRelay > Set API key.');
  const values = Object.keys(params).map(function (k) { return String(params[k]); });
  if (values.some(function (v) { return v.indexOf(key) >= 0; })) {
    throw new Error('OddsRelay: a formula argument holds your API key. Take it out of the formula.');
  }
  if (cap !== null) {
    const quote = JSON.parse(request_(buildUrl_(path, Object.assign({}, params, { quote: 'true' })), key).text);
    const refusal = quoteRefusal_(quote, cap);
    if (refusal) throw new Error(refusal);
  }
  return request_(buildUrl_(path, params), key);
}

/** GET a route as JSON: cached briefly, and quoted first when cap is a number. */
function getJson_(path, params, cap) {
  const key = readKey_();
  const cache = CacheService.getScriptCache();
  const id = cacheId_([key, buildUrl_(path, params)]);
  const hit = key && cache.get(id);
  if (hit) return JSON.parse(hit);
  const text = quotedReply_(key, path, params, cap).text;
  try {
    cache.put(id, text, CACHE_SECONDS);
  } catch (e) {
    // Caching is best effort: a reply over CacheService's size limit is just not kept.
  }
  return JSON.parse(text);
}

/** One GET, with one short wait on a 429. Returns the text and headers of a 200; throws a cell-ready message otherwise. */
function request_(url, key) {
  for (let attempt = 1; ; attempt++) {
    let res;
    try {
      res = fetch_(url, key);
    } catch (e) {
      const why = redact_(e && e.message ? e.message : e, key).replace(/:?\s*https?:\/\/\S+/g, ''); // the address says nothing in a cell
      if (/time(d )?out/i.test(why)) throw new Error('OddsRelay: the answer took too long. Try again in a few minutes.');
      throw new Error('OddsRelay: could not reach the API (' + why + ').');
    }
    const status = res.getResponseCode();
    const text = bodyText_(res);
    if (status === 200) return { text: text, headers: res.getHeaders() };
    const wait = Number(headerValue_(res.getHeaders(), 'Retry-After'));
    if (status === 429 && attempt === 1 && wait > 0 && wait <= MAX_RETRY_WAIT_S) {
      Utilities.sleep(wait * 1000);
      continue;
    }
    throw new Error(redact_(errorMessage_(status, text, wait > 0 ? wait : ''), key));
  }
}

function fetch_(url, key) {
  return UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + key, 'Accept-Encoding': 'gzip' },
    muteHttpExceptions: true,
    timeoutSeconds: FETCH_TIMEOUT_S,
  });
}

// Decompresses when the body still carries the gzip header; text otherwise (UrlFetchApp may have done it already).
function bodyText_(res) {
  if (isGzip_(res.getContent())) {
    return Utilities.ungzip(res.getBlob().setContentType('application/x-gzip')).getDataAsString('UTF-8');
  }
  return res.getContentText('UTF-8');
}
