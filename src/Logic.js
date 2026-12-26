// Pure helpers for the OddsRelay Sheets add-on: URLs, the token cap, replies to rows, error text.
// No Google service is used here, so the tests run this file in Node.
// Apps Script shares one global scope across files, so Code.gs calls these directly.
// Names end in "_" so they are private: not callable from a cell or from the sidebar.

const API_BASE = 'https://api.oddsrelay.io';
// The info.version of the OpenAPI file this add-on was written against.
const CONTRACT_VERSION = '2026-07-08';
const BOARD_TYPES = ['standard', '2up', 'dutching', 'each-way', 'extra-place', 'bog', 'two-up', 'each_way', 'extra_place'];
// ponytail: a guess, not measured. The formula's max_tokens argument raises or lowers it.
const DEFAULT_MAX_TOKENS = 500;

const BOARD_HEADER = ['Commence time', 'Sport', 'Event', 'Market', 'Outcome', 'Line', 'Side', 'Venue', 'Price',
  'Available', 'Places', 'Place fraction', 'Dutch id', 'Link', 'Event id'];
// The table a refresh box fills: the board without its links, then when each price was read and the event's sport key.
const SHEET_HEADER = BOARD_HEADER.filter(function (h) { return h !== 'Link'; }).concat('Last read', 'Sport key');
const FILTERS_CHANGED = 'The filters have changed since these prices were loaded. Untick the box and tick it to load them.';
const KEPT_NO_LONGER = 'These prices are no longer kept. Untick the box and tick it to load them again.';
const SPORTS_HEADER = ['Key', 'Group', 'Title', 'Active', 'Outrights', 'Markets'];
const BOOKMAKERS_HEADER = ['Key', 'Name', 'Exchange'];

/** A cell value: null and undefined become an empty cell. */
function cell_(value) {
  return value === null || value === undefined ? '' : value;
}

/** "a, b", a number, or a range (a 2D array) to "a,b"; nothing given gives undefined. */
function listParam_(value) {
  const items = [];
  (function walk(v) {
    if (Array.isArray(v)) return v.forEach(walk);
    if (v === null || v === undefined) return;
    String(v).split(',').forEach(function (s) {
      s = s.trim();
      if (s) items.push(s);
    });
  })(value);
  return items.length ? items.join(',') : undefined;
}

/** The path and query for a matched board. Throws on a type the API does not serve. */
function boardRequest_(type, filters) {
  const t = String(cell_(type)).trim().toLowerCase();
  if (BOARD_TYPES.indexOf(t) < 0) {
    throw new Error('OddsRelay: unknown board type. Use standard, 2up, dutching, each-way, extra-place or bog.');
  }
  // The matched boards are served for the UK & Ireland only; naming it lets an account with another home region ask.
  const params = { region: 'uk' };
  ['sports', 'bookmakers', 'exchanges', 'markets'].forEach(function (name) {
    const v = listParam_(filters[name]);
    if (v) params[name] = v;
  });
  return { path: '/v2/odds/' + t, params: params };
}

/** An optional region argument as a query: blank gives none (the API then reads uk). Never echoes what was typed. */
function regionParam_(value) {
  const r = String(cell_(value)).trim().toLowerCase();
  if (!r) return {};
  if (!/^[a-z]+$/.test(r)) throw new Error('OddsRelay: region must be one code, such as uk or us.');
  return { region: r };
}

/** The token cap for one formula: blank means the default. */
function maxTokensParam_(value) {
  if (value === '' || value === null || value === undefined) return DEFAULT_MAX_TOKENS;
  const n = Number(value);
  if (!isFinite(n) || n < 0) throw new Error('OddsRelay: max_tokens must be a number, 0 or more.');
  return n;
}

function buildUrl_(path, params) {
  const query = Object.keys(params || {})
    .filter(function (k) { return params[k] !== undefined && params[k] !== ''; })
    .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); })
    .join('&');
  return API_BASE + path + (query ? '?' + query : '');
}

/** Why a quoted call must not be made, or null when it fits under the cap. */
function quoteRefusal_(quote, cap) {
  const cost = quote && quote.cost;
  if (typeof cost !== 'number') return 'OddsRelay: the quote came back without a cost, so nothing was fetched.';
  if (cost > cap) {
    return 'OddsRelay: this call would cost ' + cost + ' tokens, above the cap of ' + cap +
      '. Name the markets you want, narrow sports or bookmakers, or raise max_tokens.';
  }
  return null;
}

/** A matched board (envelope or bare) to rows under BOARD_HEADER: one row per back or lay offer. */
function boardRows_(body) {
  return [BOARD_HEADER].concat(offerRows_(body, function (row) { return row; }));
}

/** The same rows under SHEET_HEADER. */
function sheetRows_(body) {
  const link = BOARD_HEADER.indexOf('Link');
  const venue = BOARD_HEADER.indexOf('Venue');
  const seen = (body && body.meta && body.meta.last_seen) || {};
  return [SHEET_HEADER].concat(offerRows_(body, function (row, ev) {
    return row.filter(function (_, i) { return i !== link; }).concat(lastRead_(seen[row[venue]], ev.sport_key), cell_(ev.sport_key));
  }));
}

/** When a bookmaker's board for this event's sport was last read: its entry for the sport the key is, or starts with. */
function lastRead_(bySport, sportKey) {
  const key = String(sportKey);
  const sport = Object.keys(bySport || {}).filter(function (s) { return key === s || key.indexOf(s + '_') === 0; })
    .sort(function (a, b) { return b.length - a.length; })[0];
  return sport ? cell_(bySport[sport]) : '';
}

/** The first row of a refresh box's table: state, when it was read, tokens spent, tokens left, a note. */
function statusRow_(state, at, cost, left, note) {
  const row = [state, at, cost, left, note].map(cell_);
  while (row.length < SHEET_HEADER.length) row.push('');
  return row;
}

function offerRows_(body, finish) {
  const events = Array.isArray(body) ? body : (body && body.data) || [];
  const rows = [];
  events.forEach(function (ev) {
    const name = ev.home_team && ev.away_team ? ev.home_team + ' v ' + ev.away_team : ev.event_name || ev.venue;
    (ev.markets || []).forEach(function (market) {
      (market.outcomes || []).forEach(function (o) {
        function add(side, x) {
          rows.push(finish([ev.commence_time, ev.sport_title, name, market.key, o.name, o.point, side,
            x.bookmaker || x.exchange, x.price, x.available, x.places, x.place_fraction, x.dutch_id, x.link,
            ev.event_id].map(cell_), ev));
        }
        (o.back || []).forEach(function (x) { add('back', x); });
        const lay = o.lay;
        if (Array.isArray(lay)) {
          lay.forEach(function (x) { add('lay', x); });
        } else if (lay) {
          (lay.win || []).forEach(function (x) { add('lay win', x); });
          (lay.place || []).forEach(function (x) { add('lay place', x); });
        }
      });
    });
  });
  return rows;
}

/** One page of /v2/sports to rows under SPORTS_HEADER (no header). */
function sportsRows_(body) {
  return ((body && body.data) || []).map(function (s) {
    return [s.key, s.group, s.title, s.active, s.has_outrights, (s.markets || []).join(',')].map(cell_);
  });
}

/** /v2/bookmakers to rows under BOOKMAKERS_HEADER (no header). */
function bookmakerRows_(body) {
  return ((body && body.data) || []).map(function (b) {
    return [b.key, b.name, b.is_exchange].map(cell_);
  });
}

/** A header's value, whatever case the runtime gives its name. */
function headerValue_(headers, name) {
  const wanted = name.toLowerCase();
  const found = Object.keys(headers || {}).filter(function (k) { return k.toLowerCase() === wanted; })[0];
  return found === undefined ? '' : String(headers[found]);
}

/** The text a cell shows for a failed call. The caller removes the key from it. */
function errorMessage_(status, text, retryAfter) {
  let err = {};
  try {
    const body = JSON.parse(text);
    if (body && body.error) err = body.error;
  } catch (e) {
    // An empty or non-JSON body (the front door's own 429 and 502) keeps the status alone.
  }
  const code = err.code || 'http_' + status;
  if (status === 401) {
    return 'OddsRelay: the API refused this key (' + code + '). Check it in Extensions > OddsRelay > Set API key.';
  }
  if (status === 429) {
    return 'OddsRelay: rate limited. Try again in ' + (retryAfter || 'a few') + ' seconds.';
  }
  return 'OddsRelay: ' + code + (err.message ? ': ' + err.message : '') +
    (err.request_id ? ' (request ' + err.request_id + ')' : '');
}

/** True when bytes (signed, as Apps Script gives them, or not) start with the gzip header. */
function isGzip_(bytes) {
  return bytes.length > 1 && (bytes[0] & 0xff) === 0x1f && (bytes[1] & 0xff) === 0x8b;
}

/** Text with every copy of the key replaced. */
function redact_(text, key) {
  return key ? String(text).split(key).join('[hidden]') : String(text);
}

/** A key an HTTP header can carry: printable ASCII, no spaces. */
function validKey_(key) {
  return /^[\x21-\x7e]+$/.test(key);
}

// ---- The closing odds tracker: bets typed in rows, each one's prices looked up in that day's closing odds. ----

// The headings the tracker's table needs, in any order and with other columns between them.
const BET_HEADINGS = ['date', 'competition', 'match', 'market', 'pick', 'bookmaker', 'first price', 'closing price',
  'average close', 'bookmakers', 'note'];
// Each competition's sport keys: the same one is kept under several names, and a key also covers longer ones it starts.
const COMPETITIONS = {
  'Premier League': ['soccer_premier_league', 'soccer_english_premier_league', 'soccer_england_premier_league'],
  Championship: ['soccer_the_championship', 'soccer_england_championship', 'soccer_english_championship', 'soccer_championship'],
  'League One': ['soccer_league_one', 'soccer_english_league_one', 'soccer_england_league_one'],
  'League Two': ['soccer_league_two', 'soccer_english_league_two', 'soccer_england_league_two'],
  'FA Cup': ['soccer_fa_cup', 'soccer_english_fa_cup', 'soccer_england_fa_cup'],
  'League Cup': ['soccer_efl_cup', 'soccer_carabao_cup', 'soccer_english_league_cup', 'soccer_england_efl_cup'],
  'Scottish Premiership': ['soccer_scottish_premiership', 'soccer_scotland_premiership', 'soccer_premiership'],
  'Champions League': ['soccer_uefa_champions_league', 'soccer_uefa_club_competitions_champions_league', 'soccer_champions_league'],
  'Europa League': ['soccer_uefa_europa_league', 'soccer_uefa_club_competitions_europa_league', 'soccer_europa_league'],
  'Conference League': ['soccer_uefa_conference_league', 'soccer_uefa_club_competitions_conference_league',
    'soccer_europa_conference_league', 'soccer_conference_league'],
  'La Liga': ['soccer_spain_la_liga', 'soccer_laliga', 'soccer_la_liga'],
  'Serie A': ['soccer_serie_a', 'soccer_italy_serie_a', 'soccer_italian_serie_a'],
  Bundesliga: ['soccer_bundesliga', 'soccer_germany_bundesliga', 'soccer_german_bundesliga'],
  'Ligue 1': ['soccer_ligue_1', 'soccer_france_ligue_1', 'soccer_french_ligue_1'],
  Eredivisie: ['soccer_eredivisie', 'soccer_europe_netherlands_eredivisie', 'soccer_netherlands_eredivisie'],
  'Primeira Liga': ['soccer_primeira_liga', 'soccer_portugal_primeira_liga', 'soccer_portuguese_primeira_liga'],
  MLS: ['soccer_mls', 'soccer_us_major_league_soccer'],
  NFL: ['american_football_nfl'],
  NBA: ['basketball_nba', 'basketball_basketball', 'basketball_usa_nba'],
  NHL: ['ice_hockey_nhl'],
};
const BET_MARKETS = {
  'Match winner': ['h2h'],
  'Over/under': ['over_under', 'over_under_points'],
  'Both teams to score': ['btts'],
};
const MAX_SPORTS = 20; // the API's most sport keys in one call
const NOT_REAL = /esoccer|efootball|esports|virtual|_srl|matchday_statistics|2k|cyber|gg_league/; // computer games and markets on statistics
const TEAM_KIND = /^(u\d\d|w|res|youth)$/; // a word that makes it another team of the same club
const NAME_WORDS = {
  fc: '', afc: '', cf: '', sc: '', the: '', al: '', women: 'w', ladies: 'w', reserves: 'res', r: 'res', ii: 'res', utd: 'united',
  man: 'manchester', nottm: 'nottingham', sheff: 'sheffield', weds: 'wednesday', wolverhampton: 'wolves', brom: 'bromwich',
  spurs: 'tottenham', qpr: 'queens park rangers', psg: 'paris saint germain', sg: 'saint germain', st: 'saint', atl: 'atletico',
  barca: 'barcelona', hearts: 'heart of midlothian', boro: 'middlesbrough', middlesbro: 'middlesbrough',
  wed: 'wednesday', acc: 'accrington', mk: 'milton keynes', peterboro: 'peterborough',
};
const SHORT_NAMES = {
  'crystal p': 'crystal palace', 'bristol r': 'bristol rovers', 'bristol c': 'bristol city', 'leyton o': 'leyton orient',
  'notts co': 'notts county',
  // Clubs whose whole name is part of another's become one word, so that Dundee is never taken for Dundee United.
  dundee: 'dundeefc', 'dundee fc': 'dundeefc', 'queens park': 'queensparkfc', 'queens park fc': 'queensparkfc',
  'paris fc': 'parisfc', 'sc villa': 'scvilla', 'carrick rangers': 'carrickrangers', 'real sociedad b': 'realsociedadb',
};

/** A team name as plain words, so "Man Utd" and "Manchester United" read the same. */
function words_(name) {
  const plain = String(cell_(name)).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f'’.]/g, '');
  return (Object.prototype.hasOwnProperty.call(SHORT_NAMES, plain) ? SHORT_NAMES[plain] : plain)
    .replace(/&/g, ' and ').split(/[^a-z0-9]+/)
    .map(function (w) { return Object.prototype.hasOwnProperty.call(NAME_WORDS, w) ? NAME_WORDS[w] : w; })
    .join(' ').split(' ').filter(Boolean);
}

/** How well what was typed fits a team's name: 2 the same words, 1 all the words of the shorter one, 0 no. */
function teamFit_(typed, name) {
  const a = words_(typed);
  const b = words_(name);
  const inA = function (w) { return a.indexOf(w) >= 0; };
  const inB = function (w) { return b.indexOf(w) >= 0; };
  if (!a.length || !b.length) return 0;
  if (a.concat(b).some(function (w) { return TEAM_KIND.test(w) && !(inA(w) && inB(w)); })) return 0;
  return (a.every(inB) ? 1 : 0) + (b.every(inA) ? 1 : 0);
}

/** The match a person means by one team or "Home v Away": { event }, or { note } when it is none or several. */
function findMatch_(events, typed) {
  const sides = String(cell_(typed)).split(/\s+(?:v|vs|versus|-|–)\.?\s+/i);
  function fit(ev) {
    const h = ev.home_team;
    const a = ev.away_team;
    if (sides.length < 2) return Math.max(teamFit_(typed, h), teamFit_(typed, a));
    return Math.max(Math.min(teamFit_(sides[0], h), teamFit_(sides[1], a)), Math.min(teamFit_(sides[0], a), teamFit_(sides[1], h)));
  }
  function same(x, y) {
    return teamFit_(x.home_team, y.home_team) && teamFit_(x.away_team, y.away_team);
  }
  const best = Math.max.apply(null, events.map(fit).concat(0));
  const named = best ? events.filter(function (ev) { return fit(ev) === best; }) : [];
  // And the same match under its other names: a stray copy under the very name typed must not beat the real one.
  const found = events.filter(function (ev) { return named.some(function (n) { return same(ev, n); }); });
  // Most bookmakers first: the best known matches, and of a match kept twice (once with a wrong start) the real one.
  const names = distinct_((best ? found : events.slice()).sort(function (x, y) {
    return (y.bookmakers || []).length - (x.bookmakers || []).length;
  }).map(matchName_));
  if (!best) return { note: 'No match by that name that day' + (names.length ? '. Some that were: ' + names.slice(0, 6).join('; ') : '') + '.' };
  const other = found.filter(function (ev) { return !same(ev, found[0]); });
  if (other.length) return { note: 'More than one match fits. Type both teams: ' + names.slice(0, 6).join('; ') + '.' };
  return { event: found[0] };
}

function matchName_(ev) {
  return ev.home_team + ' v ' + ev.away_team;
}

function distinct_(list) {
  return list.filter(function (x, i) { return list.indexOf(x) === i; });
}

/** Which side of a match a name is: home, away, draw, or '' when it cannot be told. */
function sideOf_(name, ev) {
  const t = String(cell_(name)).trim().toLowerCase();
  if (/^(the )?(draw|tie|x)$/.test(t)) return 'draw';
  if (/^(home|1)$/.test(t)) return 'home';
  if (/^(away|2)$/.test(t)) return 'away';
  function likeness(team) { // the shared words, but not one both teams have, such as "women"
    const a = words_(t).filter(isName);
    const b = words_(team).filter(isName);
    return 2 * a.filter(function (w) { return b.indexOf(w) >= 0; }).length / (a.length + b.length || 1);
  }
  function isName(w) { return !TEAM_KIND.test(w); }
  const h = likeness(ev.home_team);
  const a = likeness(ev.away_team);
  return h === a ? '' : h > a ? 'home' : 'away';
}

/** A test for the outcomes a pick means, or a string saying how to type it. */
function pickTest_(market, pick, ev) {
  const text = String(cell_(pick)).trim();
  if (market === 'Match winner') {
    const side = sideOf_(text, ev);
    if (!side) return 'Type the pick as ' + ev.home_team + ', Draw or ' + ev.away_team + '.';
    return function (o) { return sideOf_(o.name, ev) === side; };
  }
  if (market === 'Both teams to score') {
    if (!/^(yes|no)$/i.test(text)) return 'Type the pick as Yes or No.';
    return function (o) { return String(o.name).toLowerCase() === text.toLowerCase(); };
  }
  const line = /^(over|under)\s*(\d+(?:\.\d+)?)\s*(\w*)/i.exec(text);
  if (!line) return 'Type the pick as Over 2.5 or Under 2.5.';
  return function (o) {
    const is = /^(over|under)\s+(\d+(?:\.\d+)?)\s*(\w*)/i.exec(o.name);
    if (!is || is[1].toLowerCase() !== line[1].toLowerCase() || Number(is[2]) !== Number(line[2])) return false;
    return line[3] ? is[3].toLowerCase() === line[3].toLowerCase() : /^(goals|points|)$/i.test(is[3]); // never corners or cards
  };
}

/** The table's place in a sheet's values: its heading row, and each heading's column. Null when it is not there. */
function betTable_(values) {
  for (let row = 0; row < values.length; row++) {
    const col = {};
    values[row].forEach(function (v, c) { col[String(v).trim().toLowerCase()] = c; });
    if (BET_HEADINGS.every(function (h) { return h in col; })) return { row: row, col: col };
  }
  return null;
}

/** The Note of a row whose pick had no closing price: it names what was asked, so the same question is never paid for twice. */
function noPrice_(bookmaker, pick) {
  return 'No closing price' + (bookmaker && ' at ' + bookmaker) + ' for ' + pick + '.';
}

/** One bet's cells from a page of closing odds: { cells, size: the match's bookmakers }, or { note } when it is not on this page. */
function closingCells_(events, bet, start) {
  const found = findMatch_(events, bet.match);
  if (!found.event) return found;
  const ev = found.event;
  const wanted = pickTest_(bet.market, bet.pick, ev);
  const name = matchName_(ev) + ', ' + start(ev.commence_time);
  const size = (ev.bookmakers || []).length;
  if (typeof wanted === 'string') return { size: size, cells: { note: name + '. ' + wanted } };
  const prices = [];
  (ev.bookmakers || []).forEach(function (b) {
    const outcomes = [];
    (b.markets || []).forEach(function (m) {
      if (BET_MARKETS[bet.market].indexOf(m.key) >= 0) Array.prototype.push.apply(outcomes, m.outcomes || []);
    });
    const o = outcomes.filter(function (x) { return x.close_price > 1 && wanted(x); })[0];
    if (o) prices.push({ key: b.key, first: o.open_price, close: o.close_price });
  });
  if (!prices.length) return { size: size, cells: { note: name + '. ' + noPrice_('', bet.pick) } };
  function mean(field) {
    return prices.reduce(function (sum, p) { return sum + p[field]; }, 0) / prices.length;
  }
  const cells = { 'average close': mean('close'), bookmakers: prices.length, note: name };
  const mine = bet.bookmaker ? prices.filter(function (p) { return p.key === bet.bookmaker; })[0] : { first: mean('first'), close: mean('close') };
  if (mine) {
    cells['first price'] = mine.first;
    cells['closing price'] = mine.close;
  } else {
    cells.note = name + '. ' + noPrice_(bet.named, bet.pick);
  }
  return { size: size, cells: cells };
}

/** 49539 as "49,539". */
function thousands_(n) {
  return String(n).replace(/\B(?=(\d{3})+$)/g, ',');
}

/** "49,339 left.", after `lead`. An account with no limit answers "unlimited". */
function left_(lead, n) {
  return n === 'unlimited' ? 'This key has no limit.' : lead + thousands_(n) + ' left.';
}

function count_(n, one) {
  return n + ' ' + one + (n === 1 ? '' : 's');
}
