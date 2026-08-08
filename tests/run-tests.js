'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function parts(date, timeZone) {
  const values = {};
  new Intl.DateTimeFormat('en-GB', {
    timeZone,
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit',
    hourCycle: 'h23', weekday: 'long'
  }).formatToParts(date).forEach((part) => {
    if (part.type !== 'literal') values[part.type] = part.value;
  });
  return values;
}

function offset(date, timeZone) {
  const p = parts(date, timeZone);
  const asUtc = Date.UTC(
    Number(p.year), Number(p.month) - 1, Number(p.day),
    Number(p.hour), Number(p.minute), Number(p.second)
  );
  const minutes = Math.round((asUtc - date.getTime()) / 60000);
  const sign = minutes >= 0 ? '+' : '-';
  const absolute = Math.abs(minutes);
  return sign + String(Math.floor(absolute / 60)).padStart(2, '0') + String(absolute % 60).padStart(2, '0');
}

function formatDate(dateValue, timeZone, pattern) {
  const date = new Date(dateValue);
  const p = parts(date, timeZone);
  const replacements = {
    yyyy: p.year,
    MM: p.month,
    dd: p.day,
    HH: p.hour,
    mm: p.minute,
    ss: p.second,
    EEEE: p.weekday,
    Z: offset(date, timeZone)
  };
  let result = pattern;
  Object.keys(replacements).sort((a, b) => b.length - a.length).forEach((token) => {
    result = result.split(token).join(replacements[token]);
  });
  return result.replace(/'/g, '');
}

function loadScript(overrides = {}) {
  const context = {
    Object, Array, Boolean, Date, Error, JSON, Math, Number, String,
    encodeURIComponent, isNaN,
    Utilities: { formatDate },
    PropertiesService: {
      getScriptProperties() {
        return {
          getProperty() { return null; },
          setProperty() {}
        };
      }
    },
    UrlFetchApp: {},
    SpreadsheetApp: {},
    ScriptApp: {},
    ...overrides
  };
  vm.createContext(context);
  const source = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
  vm.runInContext(source, context, { filename: 'Code.gs' });
  return context;
}

const tests = [];
function test(name, fn) { tests.push({ name, fn }); }

test('filters by the UK-local Friday to Sunday day', () => {
  const app = loadScript();
  assert.equal(app.isWeekendInUk_(new Date('2026-01-09T12:00:00Z')), true);
  assert.equal(app.isWeekendInUk_(new Date('2026-01-10T12:00:00Z')), true);
  assert.equal(app.isWeekendInUk_(new Date('2026-01-11T12:00:00Z')), true);
  assert.equal(app.isWeekendInUk_(new Date('2026-01-12T12:00:00Z')), false);
  assert.equal(app.isWeekendInUk_(new Date('2026-08-06T23:30:00Z')), true);
});

test('labels winter GMT and summer BST correctly', () => {
  const app = loadScript();
  assert.equal(app.formatUkKickoff_(new Date('2026-01-10T15:00:00Z')), '2026-01-10 15:00 GMT');
  assert.equal(app.formatUkKickoff_(new Date('2026-07-10T15:00:00Z')), '2026-07-10 16:00 BST');
});

test('converts kickoff to South African local time', () => {
  const app = loadScript();
  const game = {
    id: 91,
    kickoff: new Date('2026-07-10T15:00:00Z'),
    competition: 'Test', home: 'South Africa', away: 'New Zealand',
    stadium: '', city: '', status: 'Not Started'
  };
  const rows = app.buildFixtureRows_([game], new Date('2026-01-01T00:00:00Z'));
  assert.equal(rows[0][7], '2026-07-10 17:00');
});

test('normalises documented fixture fields and deduplicates Fixture IDs', () => {
  const app = loadScript();
  const raw = {
    id: 123,
    date: '2026-09-12T14:00:00+00:00',
    league: { name: 'United Rugby Championship' },
    teams: { home: { name: 'Bulls' }, away: { name: 'Stormers' } },
    venue: { name: 'Loftus Versfeld', city: 'Pretoria' },
    status: { short: 'NS', long: 'Not Started' }
  };
  const first = app.normaliseGame_(raw);
  const changed = app.normaliseGame_({ ...raw, venue: { name: 'New Venue', city: 'Pretoria' } });
  const rows = app.buildFixtureRows_([first, changed], new Date('2026-01-01T00:00:00Z'));
  assert.equal(rows.length, 1);
  assert.equal(rows[0][0], '123');
  assert.equal(rows[0][8], 'New Venue');
  assert.equal(rows[0][10], 'Not Started');
});

test('rejects a malformed API response envelope', () => {
  const app = loadScript({
    UrlFetchApp: {
      fetch() {
        return { getResponseCode: () => 200, getContentText: () => '{"results":1}' };
      }
    }
  });
  assert.throws(() => app.apiGet_('/games', { team: 1 }, 'mock-key'), /unexpected response/);
});

test('a missing key fails before any spreadsheet access', () => {
  let spreadsheetAccessed = false;
  const app = loadScript({
    SpreadsheetApp: {
      getActiveSpreadsheet() { spreadsheetAccessed = true; throw new Error('must not run'); }
    }
  });
  assert.throws(() => app.refreshFixtures(), /RUGBY_API_KEY is missing/);
  assert.equal(spreadsheetAccessed, false);
});

test('an API failure leaves spreadsheet APIs untouched', () => {
  let spreadsheetAccessed = false;
  const app = loadScript({
    PropertiesService: {
      getScriptProperties() {
        return {
          getProperty(name) {
            if (name === 'RUGBY_API_KEY') return 'mock-key';
            if (name === 'RUGBY_TEAM_IDS_V1') {
              return JSON.stringify({ springboks: 1, bulls: 2, sharks: 3, stormers: 4, lions: 5 });
            }
            return null;
          },
          setProperty() {}
        };
      }
    },
    UrlFetchApp: {
      fetch() {
        return { getResponseCode: () => 503, getContentText: () => '' };
      }
    },
    SpreadsheetApp: {
      getActiveSpreadsheet() { spreadsheetAccessed = true; throw new Error('must not run'); }
    }
  });
  assert.throws(() => app.refreshFixtures(), /HTTP 503/);
  assert.equal(spreadsheetAccessed, false);
});

let failures = 0;
for (const entry of tests) {
  try {
    entry.fn();
    console.log('PASS ' + entry.name);
  } catch (error) {
    failures += 1;
    console.error('FAIL ' + entry.name);
    console.error(error.stack || error.message);
  }
}

if (failures) {
  process.exitCode = 1;
} else {
  console.log('\n' + tests.length + ' mocked checks passed.');
}
