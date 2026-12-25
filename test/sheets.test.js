// Runs src/Logic.js and src/Code.gs in one Node vm context, as Apps Script runs them in one global scope,
// with Google's services stubbed. Replies come from the API description's examples. No network.
const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const zlib = require('node:zlib');

const src = path.join(__dirname, '..', 'src');
const fixture = (name) => fs.readFileSync(path.join(__dirname, 'fixtures', name), 'utf8');
const plain = (value) => JSON.parse(JSON.stringify(value)); // values from the vm realm, for deepEqual
const KEY = 'sheets-test-key-a1b2c3d4';

function response(status, body, headers = {}) {
  const bytes = Buffer.isBuffer(body) ? body : Buffer.from(body, 'utf8');
  return {
    getResponseCode: () => status,
    getContent: () => Array.from(new Int8Array(bytes.buffer, bytes.byteOffset, bytes.length)),
    getContentText: () => bytes.toString('utf8'),
    getHeaders: () => headers,
    getBlob: () => ({ bytes, setContentType() { return this; } }),
  };
}

/** A fresh add-on. `reply(url)` answers each fetch; every fetch is recorded in `calls`. */
function addon({ key = KEY, reply = () => response(200, '{}') } = {}) {
  const props = new Map(key ? [['ODDSRELAY_KEY', key]] : []);
  const cache = new Map();
  const calls = [];
  const slept = [];
  const menu = [];
  const at = { cell: 'A1' }; // the cell the formula sits in
  const ctx = vm.createContext({
    UrlFetchApp: { fetch: (url, options) => { calls.push({ url, options }); return reply(url, calls.length); } },
    PropertiesService: {
      getUserProperties: () => ({
        getProperty: (k) => (props.has(k) ? props.get(k) : null),
        setProperty: (k, v) => props.set(k, v),
        deleteProperty: (k) => props.delete(k),
        deleteAllProperties: () => props.clear(),
      }),
    },
    CacheService: { getScriptCache: () => ({
      get: (k) => cache.get(k) ?? null,
      put: (k, v) => cache.set(k, v),
      putAll: (o, seconds) => { assert.ok(seconds <= 21600); for (const [k, v] of Object.entries(o)) { assert.ok(v.length <= 100000); cache.set(k, v); } },
      remove: (k) => cache.delete(k),
    }) },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' },
      computeDigest: (alg, value) => Array.from(new Int8Array(crypto.createHash('sha256').update(value).digest())),
      base64EncodeWebSafe: (bytes) => Buffer.from(bytes).toString('base64url'),
      base64Encode: (bytes) => Buffer.from(bytes).toString('base64'),
      base64Decode: (text) => Array.from(Buffer.from(text, 'base64')),
      newBlob: (data) => ({ bytes: Buffer.from(data) }),
      gzip: (blob) => ({ getBytes: () => Array.from(zlib.gzipSync(blob.bytes)) }),
      ungzip: (blob) => ({ getDataAsString: () => zlib.gunzipSync(blob.bytes).toString('utf8') }),
      sleep: (ms) => slept.push(ms),
    },
    SpreadsheetApp: {
      getActive: () => ({ getId: () => 'doc-1' }),
      getActiveRange: () => ({ getA1Notation: () => at.cell, getSheet: () => ({ getSheetId: () => 7 }) }),
      getUi: () => ({
        createAddonMenu() {
          const m = { addItem: (label, fn) => { menu.push(fn); return m; }, addToUi: () => {} };
          return m;
        },
      }),
    },
  });
  for (const file of ['Logic.js', 'Code.gs']) {
    vm.runInContext(fs.readFileSync(path.join(src, file), 'utf8'), ctx, { filename: file });
  }
  return { ctx, props, cache, calls, slept, menu, at };
}

test('board request: ranges and comma lists become query values; aliases pass', () => {
  const { ctx } = addon();
  const req = ctx.boardRequest_(' Each_Way ', { sports: [['horse_racing'], ['']], bookmakers: 'bet365, ladbrokes,' });
  assert.equal(req.path, '/v2/odds/each_way');
  assert.equal(ctx.buildUrl_(req.path, req.params),
    'https://api.oddsrelay.io/v2/odds/each_way?region=uk&sports=horse_racing&bookmakers=bet365%2Cladbrokes');
  assert.throws(() => ctx.boardRequest_('sheets-typo-value', {}), (e) => !e.message.includes('sheets-typo'));
  assert.equal(ctx.maxTokensParam_(''), vm.runInContext('DEFAULT_MAX_TOKENS', ctx));
  assert.throws(() => ctx.maxTokensParam_('lots'), /max_tokens/);
});

test('rows: back and lay arrays, one row per offer, under the header', () => {
  const { ctx } = addon();
  const rows = plain(ctx.boardRows_(JSON.parse(fixture('v2-odds-type.bog_bare.json'))));
  assert.equal(rows[0][0], 'Commence time');
  assert.equal(rows.length, 1 + 4);
  assert.deepEqual(rows[1], ['2026-09-17T12:30:00Z', 'Horse Racing', 'Ayr', 'win', 'Bassrah', '', 'back', 'ladbrokes',
    4, '', '', '', '', 'https://www.ladbrokes.com/en/sports/event/258542357', 'or_evt_58ab94d71497']);
  assert.deepEqual(rows[4].slice(6, 10), ['lay', 'smarkets', 4.4, 75.93]);
  assert.ok(rows.every((r) => r.length === rows[0].length));
});

test('rows: each-way lays split into win and place, with terms', () => {
  const { ctx } = addon();
  const rows = plain(ctx.boardRows_(JSON.parse(fixture('v2-odds-type.each_way.json'))));
  assert.deepEqual(rows.slice(1).map((r) => r[6]), ['back', 'lay win', 'lay place']);
  assert.deepEqual(rows[1].slice(7, 12), ['kwiff', 2.7, '', 3, 0.2]);
  assert.deepEqual(rows[3].slice(7, 11), ['betfair_exchange', 2.16, 39.42, 3]);
});

test('rows: dutching legs keep their dutch id, a line and a one-name fixture', () => {
  const { ctx } = addon();
  const board = { data: [{ event_id: 'or_evt_1', sport_key: 's', sport_title: 'S', commence_time: null,
    event_name: 'Home v Away', markets: [{ key: 'totals', outcomes: [
      { name: 'Over', point: 2.5, back: [{ bookmaker: 'b1', price: 2, link: null, dutch_id: 'ab12cd34' }] }] }] }] };
  assert.deepEqual(plain(ctx.boardRows_(board))[1],
    ['', 'S', 'Home v Away', 'totals', 'Over', 2.5, 'back', 'b1', 2, '', '', '', 'ab12cd34', '', 'or_evt_1']);
  assert.equal(ctx.boardRows_({ data: [] }).length, 1);
});

test('a board formula quotes first, then fetches with the key in the header only', () => {
  const quote = fixture('v2-odds-type.quote.json');
  const board = fixture('v2-odds-type.bog_bare.json');
  const { ctx, calls } = addon({ reply: (url) => response(200, url.includes('quote=true') ? quote : board) });
  const rows = ctx.ODDSRELAY_ODDS('bog', 'horse_racing', [['ladbrokes'], ['betfred']], '', '', '');
  assert.equal(rows.length, 5);
  assert.deepEqual(calls.map((c) => c.url), [
    'https://api.oddsrelay.io/v2/odds/bog?region=uk&sports=horse_racing&bookmakers=ladbrokes%2Cbetfred&quote=true',
    'https://api.oddsrelay.io/v2/odds/bog?region=uk&sports=horse_racing&bookmakers=ladbrokes%2Cbetfred',
  ]);
  for (const c of calls) {
    assert.equal(c.options.headers.Authorization, `Bearer ${KEY}`);
    assert.equal(c.options.headers['Accept-Encoding'], 'gzip');
    assert.equal(c.options.muteHttpExceptions, true);
    assert.ok(!c.url.includes(KEY));
  }

  const all = addon({ reply: (url) => response(200, url.includes('quote=true') ? quote : board) });
  all.ctx.ODDSRELAY_ODDS('standard', 'soccer_epl', 'bet365,ladbrokes', 'betfair_exchange', 'h2h', '');
  assert.equal(all.calls[0].url, 'https://api.oddsrelay.io/v2/odds/standard?region=uk&sports=soccer_epl'
    + '&bookmakers=bet365%2Cladbrokes&exchanges=betfair_exchange&markets=h2h&quote=true');
});

test('a quote above the cap is refused and nothing else is fetched', () => {
  const { ctx, calls } = addon({ reply: () => response(200, '{"cost":900,"remaining":5000,"rate_card":"x"}') });
  assert.throws(() => ctx.ODDSRELAY_ODDS('standard', 'soccer', '', '', '', ''), /cost 900 tokens, above the cap of 500/);
  assert.equal(calls.length, 1);
  assert.throws(() => ctx.ODDSRELAY_ODDS('standard', 'soccer', '', '', '', 0), /above the cap of 0/);
  ctx.ODDSRELAY_ODDS('standard', 'soccer', '', '', '', 900);
  assert.equal(calls.length, 4);

  const noCost = addon({ reply: () => response(200, '{}') });
  assert.throws(() => noCost.ctx.ODDSRELAY_ODDS('bog', '', '', '', '', ''), /without a cost/);
  assert.equal(noCost.calls.length, 1);
});

test('the cache: a repeat is not fetched, another key is, and no key is stored', () => {
  const reply = (url) => response(200, url.includes('quote=true') ? fixture('v2-odds-type.quote.json') : '[]');
  const a = addon({ reply });
  a.ctx.ODDSRELAY_ODDS('bog', 'horse_racing', '', '', '', '');
  a.ctx.ODDSRELAY_ODDS('bog', 'horse_racing', '', '', '', '');
  assert.equal(a.calls.length, 2);
  assert.ok([...a.cache.keys(), ...a.cache.values()].every((s) => !s.includes(KEY)));
  const b = addon({ key: 'sheets-test-key-e5f6a7b8', reply });
  b.cache.set(...a.cache.entries().next().value);
  b.ctx.ODDSRELAY_ODDS('bog', 'horse_racing', '', '', '', '');
  assert.equal(b.calls.length, 2);
});

// A dutching reply in the API's shape: two legs of one dutch, and when each bookmaker's board was last read.
const DUTCHING = JSON.stringify({
  meta: { last_seen: { b_one: { american_football: '2026-12-24T21:13:09Z', american: 'wrong' }, b_two: { soccer: 'wrong' } } },
  data: [{ event_id: 'or_evt_1', sport_key: 'american_football_nfl', sport_title: 'NFL', commence_time: '2026-12-27T18:00:00Z',
    home_team: 'Home', away_team: 'Away', markets: [{ key: 'h2h', outcomes: [
      { name: 'Home', back: [{ bookmaker: 'b_one', price: 2.1, link: 'https://example.com/1', dutch_id: '528e4865' }] },
      { name: 'Away', back: [{ bookmaker: 'b_two', price: 2.05, link: null, dutch_id: '528e4865' }] }] }] }],
});
const spend = { 'x-tokens-cost': '395', 'X-Tokens-Remaining': '47215' };
const boardReply = (body = DUTCHING, headers = spend) => (url) => (url.includes('quote=true')
  ? response(200, '{"cost":395,"remaining":47610}') : response(200, body, headers));
const load = (a, box, sports = '') => plain(a.ctx.ODDSRELAY_ODDS('dutching', sports, 'b_one,b_two', '', 'h2h', 500, box));

test('a refresh box: unticked asks for nothing; ticked loads once and says what it cost', () => {
  const a = addon({ reply: boardReply() });
  assert.deepEqual(load(a, false)[0].slice(0, 5), ['Off', '', '', '', '']);
  assert.equal(load(a, false).length, 1);
  assert.equal(a.calls.length, 0);

  const rows = load(a, true);
  assert.equal(a.calls.length, 2);
  assert.equal(rows[0][0], 'Loaded');
  assert.match(rows[0][1], /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$/);
  assert.deepEqual(rows[0].slice(2, 5), [395, 47215, '']);
  assert.deepEqual(rows[1].slice(-4), ['Dutch id', 'Event id', 'Last read', 'Sport key']);
  assert.ok(!rows[1].includes('Link'));
  assert.deepEqual(rows[2], ['2026-12-27T18:00:00Z', 'NFL', 'Home v Away', 'h2h', 'Home', '', 'back', 'b_one', 2.1, '', '', '',
    '528e4865', 'or_evt_1', '2026-12-24T21:13:09Z', 'american_football_nfl']);
  assert.equal(rows[3][14], ''); // no read time for this bookmaker on this sport: never another sport's
  assert.ok(rows.every((r) => r.length === rows[0].length));
  assert.ok(!JSON.stringify(rows).includes('example.com'));
});

test('a ticked box spends once: recalculating or editing filters replays what it loaded', () => {
  const a = addon({ reply: boardReply() });
  const first = load(a, true);
  assert.deepEqual(load(a, true), first);
  const edited = load(a, true, 'tennis');
  assert.equal(a.calls.length, 2);
  assert.match(edited[0][4], /filters have changed/i);
  assert.deepEqual(edited.slice(1), first.slice(1));
  // Unticking forgets it, so ticking again loads the new filters.
  load(a, false, 'tennis');
  assert.equal(load(a, true, 'tennis')[0][4], '');
  assert.equal(a.calls.length, 4);
  assert.match(a.calls[3].url, /sports=tennis/);
  // Each formula keeps its own reply.
  a.at.cell = 'B9';
  load(a, true, 'tennis');
  assert.equal(a.calls.length, 6);
  assert.ok([...a.cache.keys(), ...a.cache.values()].every((s) => !s.includes(KEY)));
});

test('one tick buys one load: when the kept rows have gone it asks for a new tick, and spends nothing', () => {
  const a = addon({ reply: boardReply() });
  load(a, true);
  a.cache.clear(); // six hours on, or dropped early
  const gone = load(a, true);
  assert.equal(a.calls.length, 2);
  assert.equal(gone.length, 1);
  assert.equal(gone[0][0], 'Problem');
  assert.match(gone[0][4], /no longer kept\. Untick the box and tick it/);
  load(a, false);
  assert.equal(load(a, true)[0][0], 'Loaded');
  assert.equal(a.calls.length, 4);

  // A load that failed was never had, so the same tick can still get it.
  let down = true;
  const b = addon({ reply: (url) => { if (down) throw new Error('boom'); return boardReply()(url); } });
  assert.equal(load(b, true)[0][0], 'Problem');
  down = false;
  assert.equal(load(b, true)[0][0], 'Loaded');
  assert.ok([...a.props].every(([k, v]) => k === 'ODDSRELAY_KEY' || !(k + v).includes(KEY)));
});

test('a large reply is kept in pieces and comes back whole; without every piece it is not shown', () => {
  const big = JSON.parse(DUTCHING);
  for (let i = 0; i < 9000; i++) {
    big.data.push({ ...big.data[0], event_id: `or_evt_${crypto.createHash('sha1').update(String(i)).digest('hex')}` });
  }
  const a = addon({ reply: boardReply(JSON.stringify(big)) });
  const first = load(a, true);
  assert.ok(a.cache.size > 2);
  assert.deepEqual(load(a, true), first);
  assert.equal(a.calls.length, 2);
  a.cache.delete([...a.cache.keys()].at(-1));
  assert.match(load(a, true)[0][4], /no longer kept/);
  assert.equal(a.calls.length, 2);
});

test('a refresh box says what went wrong in the table, never #ERROR!', () => {
  const none = addon({ key: null });
  assert.equal(load(none, false)[0][0], 'Off');
  const noKey = load(none, true);
  assert.equal(noKey.length, 1);
  assert.equal(noKey[0][0], 'Problem');
  assert.match(noKey[0][4], /^No API key saved\. /);
  assert.equal(none.calls.length, 0);

  const dear = addon({ reply: () => response(200, '{"cost":900}') });
  assert.match(load(dear, true)[0][4], /cost 900 tokens, above the cap of 500/);
  assert.equal(dear.calls.length, 1);
  // Out of tokens is when a person decides whether to go on: one plain line, with the place to do it.
  const refusal = fixture('error-402.insufficient_tokens.json').replace('<cost>', '461').replace('<remaining>', '12');
  const broke = (body) => load(addon({ reply: () => response(402, body) }), true)[0][4];
  assert.equal(broke(refusal),
    'This needs 461 tokens and you have 12 left. Ask for less, or choose a plan at app.oddsrelay.io/billing: it works on this key at once.');
  assert.equal(broke(refusal.replace(/upgrade your plan: [^.]*/, 'talk to us about Enterprise at https://oddsrelay.io/contact')),
    'This needs 461 tokens and you have 12 left. Ask for less, or talk to us at oddsrelay.io/contact.');
  const spent = addon({ reply: () => response(402, fixture('error-402.insufficient_tokens.json')) });
  assert.match(load(spent, true)[0][4], /^This request costs (?!.*(insufficient_tokens|or_req_))/); // no code word, no request number
  const echo = addon({ reply: () => { throw new Error(`boom ${KEY}`); } });
  assert.ok(!JSON.stringify(load(echo, true)).includes(KEY));
});

test('the cost formula asks for a quote and nothing else', () => {
  const a = addon({ reply: boardReply() });
  assert.equal(a.ctx.ODDSRELAY_COST('dutching', 'soccer', [['bet365'], ['coral']], '', 'h2h'), 395);
  assert.deepEqual(a.calls.map((c) => c.url), [
    'https://api.oddsrelay.io/v2/odds/dutching?region=uk&sports=soccer&bookmakers=bet365%2Ccoral&markets=h2h&quote=true']);
  a.ctx.ODDSRELAY_COST('dutching', 'soccer', [['bet365'], ['coral']], '', 'h2h');
  assert.equal(a.calls.length, 1); // kept for a minute, like any reply
});

test('error cells: no key, refused key, 402, rate limits; the key never shows', () => {
  const none = addon({ key: null });
  assert.throws(() => none.ctx.ODDSRELAY_SPORTS(), /no API key saved/);
  assert.equal(none.calls.length, 0);

  const errorReply = (status, body, headers) => addon({ reply: () => response(status, body, headers) });
  assert.throws(() => errorReply(401, fixture('error-401.invalid_api_key.json')).ctx.ODDSRELAY_SPORTS(),
    /refused this key \(invalid_api_key\)/);
  assert.throws(() => errorReply(402, fixture('error-402.insufficient_tokens.json')).ctx.ODDSRELAY_BOOKMAKERS(),
    /insufficient_tokens: .*\(request or_req_0+\)/);
  assert.throws(() => errorReply(429, '', { 'retry-after': '30' }).ctx.ODDSRELAY_SPORTS(), /Try again in 30 seconds/);
  const echo = JSON.stringify({ error: { code: 'bad_request', message: `odd value ${KEY}` } });
  assert.throws(() => errorReply(400, echo).ctx.ODDSRELAY_SPORTS(), (e) => !e.message.includes(KEY) && /\[hidden\]/.test(e.message));
  const down = addon({ reply: () => { throw new Error(`boom ${KEY}`); } });
  assert.throws(() => down.ctx.ODDSRELAY_SPORTS(), (e) => /could not reach the API/.test(e.message) && !e.message.includes(KEY));
  // Google's own message carries the whole address, which is no use in a cell.
  const says = (text) => { let said; try { addon({ reply: () => { throw new Error(text); } }).ctx.ODDSRELAY_SPORTS(); } catch (e) { said = e.message; } return said; };
  assert.equal(says('Timeout: https://api.oddsrelay.io/v2/sports?region=uk'), 'OddsRelay: the answer took too long. Try again in a few minutes.');
  assert.equal(says('Address unavailable: https://api.oddsrelay.io/v2/sports?region=uk'), 'OddsRelay: could not reach the API (Address unavailable).');

  const filter = addon();
  assert.throws(() => filter.ctx.ODDSRELAY_ODDS('standard', KEY, '', '', '', ''), /holds your API key/);
  assert.equal(filter.calls.length, 0);
});

test('a short Retry-After is waited out once', () => {
  const sports = fixture('v2-sports.page.json').replace(/"next_cursor": "[^"]+"/, '"next_cursor": null');
  const { ctx, calls, slept } = addon({
    reply: (url, n) => (n === 1 ? response(429, fixture('error-429.too_many_requests.json'), { 'Retry-After': '2' })
      : response(200, sports)),
  });
  assert.equal(ctx.ODDSRELAY_SPORTS().length, 3);
  assert.deepEqual(slept, [2000]);
  assert.equal(calls.length, 2);

  const busy = addon({ reply: () => response(429, '', { 'Retry-After': '2' }) });
  assert.throws(() => busy.ctx.ODDSRELAY_SPORTS(), /rate limited/);
  assert.equal(busy.calls.length, 2);
});

test('gzip bodies are decompressed; sports follow the cursor', () => {
  const page1 = fixture('v2-sports.page.json');
  const page2 = JSON.stringify({ meta: { next_cursor: null }, data: [{ key: 'tennis', group: 'Tennis', title: 'Tennis',
    active: true, has_outrights: false, markets: ['h2h'] }] });
  const { ctx, calls } = addon({ reply: (url) => response(200, zlib.gzipSync(url.includes('cursor=') ? page2 : page1)) });
  const rows = plain(ctx.ODDSRELAY_SPORTS());
  assert.deepEqual(rows[0], ['Key', 'Group', 'Title', 'Active', 'Outrights', 'Markets']);
  assert.deepEqual(rows[1], ['american_football_american_football', 'American Football', 'American Football', true,
    false, 'h2h,handicap_points,over_under_points']);
  assert.deepEqual(rows[3][0], 'tennis');
  assert.match(calls[1].url, /\/v2\/sports\?cursor=eyJ/);
});

test('bookmakers formula', () => {
  const { ctx, calls } = addon({ reply: () => response(200, fixture('v2-bookmakers.catalogue.json')) });
  assert.deepEqual(plain(ctx.ODDSRELAY_BOOKMAKERS()).slice(0, 2), [['Key', 'Name', 'Exchange'], ['7bet', '7bet', false]]);
  assert.ok(!calls[0].url.includes('region'));
  // An optional region on the two list formulas; anything but one code is refused without echoing it.
  ctx.ODDSRELAY_BOOKMAKERS(' US ');
  assert.match(calls.at(-1).url, /\/v2\/bookmakers\?region=us$/);
  assert.throws(() => ctx.ODDSRELAY_SPORTS('us,global'), (e) => /region must be one code/.test(e.message) && !e.message.includes('global'));
});

test('sidebar: a refused key is not saved; status never shows the key', () => {
  const refused = addon({ key: null, reply: () => response(401, fixture('error-401.invalid_api_key.json')) });
  assert.match(refused.ctx.saveKey(` ${KEY}\n`), /refused/);
  assert.equal(refused.props.size, 0);
  assert.match(refused.ctx.saveKey('has a space'), /does not look like a key/);
  assert.equal(refused.calls.length, 1);
  const browserKey = addon({ key: null, reply: () => response(403, '{"error":{"code":"origin_not_allowed"}}') });
  assert.match(browserKey.ctx.saveKey(KEY), /not saved.*origin_not_allowed/);
  assert.equal(browserKey.props.size, 0);

  const ok = addon({ key: null });
  assert.equal(ok.ctx.keyStatus(), 'No key saved yet.');
  const said = ok.ctx.saveKey(` ${KEY} `);
  assert.ok(!said.includes(KEY.slice(-4)));
  assert.equal(ok.props.get('ODDSRELAY_KEY'), KEY);
  assert.match(ok.calls[0].url, /\/v2\/usage$/);
  assert.equal(ok.ctx.keyStatus(), 'A key is saved.');
  ok.props.set('a ticked box', 'true'); // the note that a refresh box was used goes with the key
  ok.ctx.clearKey();
  assert.equal(ok.props.size, 0);
});

test('sidebar page: its buttons reach the server functions and the field is emptied', () => {
  const server = addon({ key: null });
  const el = (id) => ({ id, value: '', textContent: '', onclick: null });
  const els = { key: el('key'), status: el('status'), save: el('save'), clear: el('clear') };
  const run = {
    withSuccessHandler(fn) { this.ok = fn; return this; },
    withFailureHandler(fn) { this.fail = fn; return this; },
  };
  for (const name of ['saveKey', 'clearKey', 'keyStatus']) run[name] = (arg) => run.ok(server.ctx[name](arg));
  const page = fs.readFileSync(path.join(src, 'Sidebar.html'), 'utf8');
  vm.runInNewContext(page.match(/<script>([\s\S]*?)<\/script>/)[1], {
    document: { getElementById: (id) => els[id] },
    google: { script: { run } },
  });
  assert.equal(els.status.textContent, 'No key saved yet.');
  els.key.value = KEY;
  els.save.onclick();
  assert.equal(els.key.value, '');
  assert.equal(els.status.textContent, 'Key saved. The API accepted it.');
  els.clear.onclick();
  assert.equal(els.status.textContent, 'Key cleared.');
  assert.equal(server.props.size, 0);
});

test('refresh: OddsRelay formulas are cleared, then written back, even when a clear fails', () => {
  const { ctx } = addon();
  let log = [];
  function sheet(formulas, locked) {
    const cells = formulas.map((row, r) => row.map((formula, c) => ({
      formula,
      clearContent() { if (locked === `${r}${c}`) throw new Error('protected'); log.push(`clear ${r}${c}`); this.formula = ''; },
      setFormula(f) { log.push(`set ${r}${c}`); this.formula = f; },
    })));
    ctx.SpreadsheetApp.getActiveSheet = () => ({ getDataRange: () => ({
      getFormulas: () => cells.map((row) => row.map((x) => x.formula)),
      getCell: (r, c) => cells[r - 1][c - 1],
    }) });
    return cells;
  }
  ctx.SpreadsheetApp.flush = () => log.push('flush');
  const formulas = [['=ODDSRELAY_SPORTS()', '', '=SUM(1)'], ['', '=oddsrelay_bookmakers()', '']];
  const cells = sheet(formulas);
  ctx.refreshFormulas();
  assert.deepEqual(log, ['clear 00', 'clear 11', 'flush', 'set 00', 'set 11']);
  assert.deepEqual(cells.map((row) => row.map((x) => x.formula)), formulas);

  log = [];
  const locked = sheet([['=ODDSRELAY_SPORTS()', '=ODDSRELAY_BOOKMAKERS()']], '01');
  assert.throws(() => ctx.refreshFormulas(), /protected/);
  assert.deepEqual(log, ['clear 00', 'set 00']);
  assert.equal(locked[0][0].formula, '=ODDSRELAY_SPORTS()');
});

test('manifest, menu and source: narrow scopes, one host, real handlers, no logging', () => {
  const manifest = JSON.parse(fs.readFileSync(path.join(src, 'appsscript.json'), 'utf8'));
  assert.equal(manifest.runtimeVersion, 'V8');
  assert.deepEqual(manifest.oauthScopes, [
    'https://www.googleapis.com/auth/script.external_request',
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
    'https://www.googleapis.com/auth/script.container.ui',
  ]);
  assert.deepEqual(manifest.urlFetchWhitelist, ['https://api.oddsrelay.io/']);

  const { ctx, menu } = addon();
  ctx.onOpen();
  assert.deepEqual(menu, ['showSidebar', 'refreshFormulas', 'fillClosingOdds']);
  menu.forEach((fn) => assert.equal(typeof ctx[fn], 'function'));

  for (const file of ['Logic.js', 'Code.gs', 'Sidebar.html']) {
    const text = fs.readFileSync(path.join(src, file), 'utf8');
    assert.doesNotMatch(text, /console\.|Logger\.|getScriptProperties|getDocumentProperties/, file);
    for (const url of text.match(/https?:\/\/[^\s'"<>)]+/g) || []) {
      assert.match(url, /^https:\/\/(api|app)\.oddsrelay\.io(\/|$)/, `${file}: ${url}`);
    }
  }
});

// ---- the closing odds tracker ----

const HEAD = ['Date', 'Competition', 'Match', 'Market', 'Pick', 'Bookmaker', 'Price taken', 'First price', 'Closing price',
  'Difference', 'Average close', 'Bookmakers', 'Note'];
const DAY = new Date('2026-12-19T00:00:00Z');
const bet = (match, market, pick, bookmaker, more = {}) =>
  [more.date ?? DAY, more.competition ?? 'Premier League', match, market, pick, bookmaker, 2, more.first ?? '', more.close ?? '', '', '', '', more.note ?? ''];

/** A tracker sheet: a title, the "Last run" line, a blank row, the headings, then the bets. Column A is empty. */
function tracker(bets, { reply, answer = 'OK', key } = {}) {
  const grid = [['', 'Closing odds tracker'], ['', 'Last run: not yet'], [''], ['', ...HEAD], ...bets.map((b) => ['', ...b])]
    .map((r) => [...r, ...Array(HEAD.length + 1 - r.length).fill('')]);
  const said = [];
  const page = fixture('v2-historical-closing.page.json');
  const a = addon({
    key,
    reply: reply || ((url) => {
      if (url.includes('/v2/bookmakers')) return response(200, '{"data":[{"key":"bet365","name":"bet365","is_exchange":false},{"key":"paddy_power","name":"Paddy Power","is_exchange":false},{"key":"betfair","name":"Betfair","is_exchange":true}]}');
      if (url.includes('quote=true')) return response(200, '{"cost":50,"remaining":49539}');
      return response(200, page, { 'X-Tokens-Cost': '50', 'x-tokens-remaining': '49489' });
    }),
  });
  a.ctx.SpreadsheetApp = {
    ...a.ctx.SpreadsheetApp,
    flush: () => {},
    getActive: () => ({ getId: () => 'doc-1', getSpreadsheetTimeZone: () => 'Europe/London', toast: (m) => said.push('toast: ' + m) }),
    getActiveSheet: () => ({
      getDataRange: () => ({ getValues: () => grid.map((r) => [...r]) }),
      getRange: (row, col, h = 1, w = 1) => ({
        setValue: (v) => { grid[row - 1][col - 1] = v; },
        setValues: (vs) => { assert.equal(vs.length, h); vs.forEach((r, i) => { assert.equal(r.length, w); r.forEach((v, j) => { grid[row - 1 + i][col - 1 + j] = v; }); }); },
      }),
    }),
    getUi: () => ({ ButtonSet: { OK: 'OK', OK_CANCEL: 'OK_CANCEL' }, Button: { OK: 'OK' }, alert: (title, text, buttons) => { said.push(text); return buttons === 'OK' ? 'OK' : answer; } }),
  };
  a.ctx.Utilities.formatDate = (d, tz, f) => {
    const p = Object.fromEntries(new Intl.DateTimeFormat('en-GB', { timeZone: tz, year: 'numeric', month: 'short', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).formatToParts(new Date(d)).map((x) => [x.type, x.value]));
    const mm = String(new Date(d).getUTCMonth() + 1).padStart(2, '0');
    return f === 'yyyy-MM-dd' ? `${p.year}-${mm}-${p.day}` : f === 'HH:mm' ? `${p.hour}:${p.minute}` : `${Number(p.day)} ${p.month} ${p.year}`;
  };
  a.ctx.fillClosingOdds();
  return { ...a, grid, said, row: (i) => Object.fromEntries(HEAD.map((h, j) => [h, grid[4 + i][1 + j]])), paid: a.calls.filter((c) => /closing/.test(c.url) && !/quote=/.test(c.url)) };
}

test('closing odds: three bets on one day and competition cost one page, and figures come from the right match and pick', () => {
  const t = tracker([
    bet('Brentford', 'Match winner', 'Newcastle Utd', 'bet365'),
    bet('Liverpool v Spurs', 'Over/under', 'over 2.5', 'Paddy Power'),
    bet('Man City', 'Both teams to score', 'Yes', ''),
  ]);
  assert.equal(t.paid.length, 1);
  const url = new URL(t.paid[0].url);
  assert.equal(url.pathname, '/v2/historical/closing');
  assert.equal(url.searchParams.get('date'), '2026-12-19');
  assert.equal(url.searchParams.get('bookmakersOnly'), 'true');
  assert.ok(url.searchParams.get('sports').split(',').includes('soccer_premier_league'));
  assert.deepEqual(url.searchParams.get('markets').split(',').sort(), ['btts', 'h2h', 'over_under', 'over_under_points']);
  for (const secret of ['Brentford', 'bet365', 'Newcastle', '2.5']) assert.ok(!t.paid[0].url.includes(secret), secret); // the bets stay in the sheet
  const data = JSON.parse(fixture('v2-historical-closing.page.json')).data;
  const main = data.find((e) => e.home_team === 'Brentford' && e.commence_time.includes('12:30')); // the 15:00 copy has no prices
  const away = main.bookmakers.map((b) => [b.key, b.markets.find((m) => m.key === 'h2h').outcomes.find((o) => /^Newcastle/.test(o.name))]);
  const mine = away.find(([k]) => k === 'bet365')[1];
  assert.equal(t.row(0)['First price'], mine.open_price);
  assert.equal(t.row(0)['Closing price'], mine.close_price);
  assert.ok(Math.abs(t.row(0)['Average close'] - away.reduce((n, [, o]) => n + o.close_price, 0) / 4) < 1e-9); // "Newcastle" and "Newcastle United"
  assert.equal(t.row(0).Bookmakers, 4);
  assert.equal(t.row(0).Note, 'Brentford v Newcastle, 12:30');
  assert.match(t.row(1).Note, /^Liverpool v Tottenham/);
  assert.ok(t.row(1)['Closing price'] > 1);
  assert.ok(t.row(2)['Closing price'] > 1, 'no bookmaker named: the average stands in');
  assert.equal(t.row(2)['Closing price'], t.row(2)['Average close']);
  assert.deepEqual([t.row(0)['Price taken'], t.row(0).Difference], [2, ''], 'what the person typed and the sheet formula are left alone');
  assert.match(t.said[0], /3 bets.*1 day.*50.*49,539/s);
  assert.match(t.grid[1][1], /^Last run: .*3 bets filled in for 50 tokens\. 49,489 left\.$/);
});

test('closing odds: an account with no limit is told so, before and after', () => {
  const t = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365')], { reply: (url) => {
    if (url.includes('/v2/bookmakers')) return response(200, '{"data":[{"key":"bet365","name":"bet365"}]}');
    if (url.includes('quote=true')) return response(200, '{"cost":50,"remaining":"unlimited"}');
    return response(200, fixture('v2-historical-closing.page.json'), { 'X-Tokens-Cost': '50', 'X-Tokens-Remaining': 'unlimited' });
  } });
  assert.match(t.said[0], /tokens\. This key has no limit\.$/);
  assert.match(t.grid[1][1], /for 50 tokens\. This key has no limit\.$/);
});

test('closing odds: Cancel spends nothing, and neither do rows already filled, days to come or an empty table', () => {
  const no = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365')], { answer: 'CANCEL' });
  assert.equal(no.paid.length, 0);
  assert.equal(no.row(0)['Closing price'], '');
  const filled = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365', { first: 3.7, close: 3.8 })]);
  assert.equal(filled.paid.length, 0);
  assert.match(filled.said[0], /Nothing to fill in/);
  const later = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365', { date: new Date(Date.now() + 86400000) })]);
  assert.equal(later.paid.length, 0);
  assert.match(later.row(0).Note, /mid-morning/);
  assert.equal(tracker([]).paid.length, 0);
});

test('closing odds: what cannot be matched says why, in plain words', () => {
  const t = tracker([
    bet('Brentfrod', 'Match winner', 'Draw', 'bet365'),
    bet('Brentford', 'Over/under', '2.5', 'bet365'),
    bet('Brentford', 'Match winner', 'Arsenal', 'bet365'),
    bet('Brentford', 'Match winner', 'Draw', 'Betfred'),
    bet('Brentford U21', 'Match winner', 'Draw', 'bet365'),
    bet('Brentford', 'Match winner', 'Draw', 'bet365', { date: '19/12/2026' }),
    bet('Brentford', 'Match winner', 'Draw', 'bet365', { competition: 'Premiership of Mars' }),
  ]);
  assert.match(t.row(0).Note, /No match by that name.*Brentford v Newcastle/);
  assert.match(t.row(1).Note, /Over 2\.5/);
  assert.match(t.row(2).Note, /Brentford, Draw or Newcastle/);
  assert.match(t.row(3).Note, /Betfred/);
  assert.equal(t.row(3)['Closing price'], '');
  assert.ok(t.row(3)['Average close'] > 1, 'the average is still given');
  const again = (pick, bookmaker) => tracker([bet('Brentford', 'Match winner', pick, bookmaker, { note: t.row(3).Note })]).paid.length;
  assert.equal(again('Draw', 'Betfred'), 0, 'a price that never was is not paid for twice');
  assert.equal(again('Draw', 'bet365'), 1, 'another bookmaker is asked for');
  assert.equal(again('Newcastle', 'Betfred'), 1, 'and so is another pick');
  assert.match(t.row(4).Note, /Brentford U21 v Crystal Palace U21/);
  assert.match(t.row(5).Note, /date/i);
  assert.match(t.row(6).Note, /Competition/);
});

test('closing odds: a second page is asked for only while a bet is still to find, and a failure keeps what was filled', () => {
  const body = JSON.parse(fixture('v2-historical-closing.page.json'));
  const seenBy = (ev, n) => ({ ...ev, bookmakers: ev.bookmakers.concat(Array.from({ length: n }, (_, i) => ({ key: 'other' + i, markets: [] }))) });
  const reply = (data, next, left) => response(200, JSON.stringify({ ...body, meta: { ...body.meta, next_cursor: next }, data }), { 'X-Tokens-Cost': '50', 'X-Tokens-Remaining': left });
  const answer = (second, first = [seenBy(body.data[0], 10)]) => (url) => {
    if (url.includes('/v2/bookmakers')) return response(200, '{"data":[{"key":"bet365","name":"bet365"}]}');
    if (url.includes('quote=true')) return response(200, '{"cost":50,"remaining":1000}');
    return url.includes('cursor=c1') ? second : reply(first, 'c1', '950');
  };
  const ok = reply(body.data.slice(1), null, '900');
  assert.equal(tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365')], { reply: answer(ok) }).paid.length, 1);
  const two = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365'), bet('Leeds', 'Match winner', 'Leeds', 'bet365')], { reply: answer(ok) });
  assert.equal(two.paid.length, 2);
  assert.ok(two.row(1)['Closing price'] > 1);
  assert.match(two.grid[1][1], /for 100 tokens\. 900 left\.$/);
  const broke = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365'), bet('Leeds', 'Match winner', 'Leeds', 'bet365')],
    { reply: answer(response(402, fixture('error-402.insufficient_tokens.json'))) });
  assert.ok(broke.row(0)['Closing price'] > 1);
  assert.match(broke.row(1).Note, /^This request costs /);

  // A day that never ends stops at the limit, and that is the most the box said it would use.
  const endless = tracker([bet('Brentfrod', 'Match winner', 'Draw', 'bet365')], { reply: answer(reply([], 'c1', '900')) });
  assert.equal(endless.paid.length, 7);
  assert.match(endless.said[0], /This uses 50 to 350 tokens\./);

  const stray = { ...body.data[0], bookmakers: body.data[0].bookmakers.slice(0, 1).map((b) => ({ ...b, key: 'stray' })) };
  const real = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365')], { reply: answer(reply([seenBy(body.data[0], 10)], null, '900'), [stray]) });
  assert.equal(real.row(0).Bookmakers, 4, 'a stray copy on the first page gives way to the real match');
  const only = tracker([bet('Brentford', 'Match winner', 'Draw', 'bet365')], { reply: answer(reply([], null, '900')) });
  assert.ok(only.row(0)['Closing price'] > 1);
  const lost = tracker([bet('Brentfrod', 'Match winner', 'Draw', 'bet365'), bet('Hull', 'Match winner', 'Draw', 'bet365', { competition: 'Championship' })], { reply: answer(ok) });
  assert.match(lost.row(0).Note, /Some that were: Brentford v Newcastle;.*Leeds United/, 'the names come from every page read, the best known first');
  assert.match(lost.row(1).Note, /^No closing odds for that day yet, or none in that competition\./, 'none are offered from another competition');
});

test('closing odds: a namesake or a stray copy never stands in for the match', () => {
  const { ctx } = addon();
  const ev = (home, away, bookmakers) => ({ home_team: home, away_team: away, bookmakers: { length: bookmakers } });
  const taken = (typed, ...events) => { const m = ctx.findMatch_(events, typed); return m.event ? ctx.matchName_(m.event) : m.note; };
  const united = ev('Dundee United', 'Celtic', 30);
  assert.equal(taken('Dundee', ev('Dundee FC', 'Falkirk', 7), united), 'Dundee FC v Falkirk');
  assert.equal(taken('Dundee Utd', ev('Dundee', 'Falkirk', 40), united), 'Dundee United v Celtic');
  const stray = ev('Newcastle', 'Brentford', 2); // one bookmaker's copy, under the very name typed
  const real = ev('Newcastle United', 'Brentford FC', 31);
  for (const typed of ['Newcastle', 'Newcastle v Brentford', 'Brentford']) assert.equal(taken(typed, stray, real), 'Newcastle United v Brentford FC');
  // The other club alone, as when the right match is on the next page: no match, so that page is read.
  for (const [typed, other] of [['Dundee', 'Dundee United'], ['Aston Villa', 'SC Villa'], ['QPR', "Queen's Park"], ['Rangers', 'Carrick Rangers'],
    ['Paris FC', 'Paris Saint-Germain'], ['Real Sociedad', 'Real Sociedad B']]) assert.match(taken(typed, ev(other, 'Somebody', 35)), /^No match/, typed);
  for (const [typed, club] of [['Villa', 'Aston Villa'], ['Sheff Wed', 'Sheffield Wednesday'], ['Crystal Palace', 'Crystal P'], ['MK Dons', 'Milton Keynes Dons'],
    ['Notts County', 'Notts Co'], ['PSG', 'Paris Saint-Germain']]) assert.equal(taken(typed, ev(club, 'Somebody', 35)), club + ' v Somebody');
  const NOT_REAL = vm.runInContext('NOT_REAL', ctx);
  assert.deepEqual(['basketball_nba_h2h_gg_league_20_mins', 'basketball_nba', 'basketball_basketball'].map((k) => NOT_REAL.test(k)), [true, false, false]);
});

