'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const source = fs.readFileSync('Code.gs', 'utf8');
let spreadsheetTouches = 0;

function formatDate(dateValue, timeZone, pattern) {
  const date = new Date(dateValue);
  const options = {
    timeZone,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hourCycle: 'h23',
  };
  const parts = Object.fromEntries(
    new Intl.DateTimeFormat('en-GB', options)
      .formatToParts(date)
      .filter((part) => part.type !== 'literal')
      .map((part) => [part.type, part.value])
  );

  if (pattern === 'yyyy-MM-dd') return `${parts.year}-${parts.month}-${parts.day}`;
  if (pattern === 'dd/MM/yyyy') return `${parts.day}/${parts.month}/${parts.year}`;
  if (pattern === 'dd/MM/yyyy HH:mm') {
    return `${parts.day}/${parts.month}/${parts.year} ${parts.hour}:${parts.minute}`;
  }
  if (pattern === "yyyy-MM-dd'T'HH:mm:ss'Z'") {
    return `${parts.year}-${parts.month}-${parts.day}T${parts.hour}:${parts.minute}:${parts.second}Z`;
  }
  throw new Error(`Unsupported test date pattern: ${pattern}`);
}

const teamIds = {
  springboks: 1,
  bulls: 2,
  sharks: 3,
  stormers: 4,
  lions: 5,
};

const scriptProperties = {
  RUGBY_API_KEY: 'test-key-not-a-real-credential',
  RUGBY_TEAM_IDS_JSON: JSON.stringify(teamIds),
};

const context = vm.createContext({
  console,
  Date,
  JSON,
  Number,
  Object,
  Array,
  String,
  Boolean,
  Math,
  Error,
  encodeURIComponent,
  Utilities: { formatDate },
  PropertiesService: {
    getScriptProperties() {
      return {
        getProperty(key) {
          return Object.prototype.hasOwnProperty.call(scriptProperties, key)
            ? scriptProperties[key]
            : null;
        },
        setProperty(key, value) {
          scriptProperties[key] = value;
        },
      };
    },
  },
  LockService: {
    getDocumentLock() {
      return { tryLock: () => true, releaseLock: () => undefined };
    },
  },
  UrlFetchApp: {
    fetch() {
      throw new Error('mock network failure');
    },
  },
  SpreadsheetApp: {
    getActiveSpreadsheet() {
      spreadsheetTouches += 1;
      throw new Error('Spreadsheet must not be touched after an API failure');
    },
  },
});

vm.runInContext(source, context, { filename: 'Code.gs' });

function run(code) {
  return vm.runInContext(code, context);
}

assert.equal(run("normaliseName_('Hollywoodbets Sharks')"), 'hollywoodbetssharks');
context.mockCandidate = {
  id: 42,
  name: 'DHL Stormers',
  national: false,
  country: { name: 'South-Africa' },
};
assert.equal(
  run('isExpectedTeamCandidate_(mockCandidate, TRACKER_CONFIG_.teams[3])'),
  true,
  'controlled aliases accept the intended South African team'
);
context.mockCandidate.name = 'Stormers Women';
assert.equal(
  run('isExpectedTeamCandidate_(mockCandidate, TRACKER_CONFIG_.teams[3])'),
  false,
  'loose name matches are rejected'
);
assert.equal(run("isWeekendInUk_(new Date('2026-08-06T23:30:00Z'))"), true);
assert.equal(run("isWeekendInUk_(new Date('2026-08-09T23:30:00Z'))"), false);

const games = [
  {
    id: 501,
    date: '2026-08-08T15:00:00+00:00',
    timestamp: 1786201200,
    league: { name: 'Test Competition' },
    teams: { home: { name: 'Bulls' }, away: { name: 'Sharks' } },
    status: { long: 'Not Started', short: 'NS' },
  },
  {
    id: 501,
    date: '2026-08-08T15:00:00+00:00',
    timestamp: 1786201200,
    league: { name: 'Test Competition' },
    teams: { home: { name: 'Bulls' }, away: { name: 'Sharks' } },
    status: { long: 'Not Started', short: 'NS' },
  },
  {
    id: 502,
    date: '2026-08-10T18:00:00+00:00',
    timestamp: 1786384800,
    league: { name: 'Test Competition' },
    teams: { home: { name: 'Lions' }, away: { name: 'Stormers' } },
    status: { long: 'Not Started', short: 'NS' },
  },
];

context.mockGames = games;
const rows = run("buildFixtureRows_(mockGames, new Date('2026-08-07T00:00:00Z'))");
assert.equal(rows.length, 1, 'duplicates are removed and weekdays are excluded');
assert.equal(rows[0][0], 501);
assert.equal(rows[0][2], 'Saturday');
assert.equal(rows[0][6], '08/08/2026 16:00');
assert.equal(rows[0][7], '08/08/2026 17:00');
assert.equal(rows[0][8], '');
assert.equal(rows[0][9], '');

assert.throws(() => run('refreshFixtures()'), /mock network failure/);
assert.equal(spreadsheetTouches, 0, 'the Sheet remains untouched after an API failure');

const manifest = JSON.parse(fs.readFileSync('appsscript.json', 'utf8'));
assert.equal(manifest.timeZone, 'Europe/London');
assert.deepEqual(manifest.urlFetchWhitelist, ['https://v1.rugby.api-sports.io/']);
assert.deepEqual(JSON.parse(JSON.stringify(run('TRACKER_CONFIG_.headers.slice()'))), [
  'Fixture ID',
  'Date',
  'Day',
  'Competition',
  'Home Team',
  'Away Team',
  'UK Kickoff',
  'South African Kickoff',
  'Stadium',
  'City',
  'Status',
  'Last Updated',
]);
assert.equal(source.includes('test-key-not-a-real-credential'), false);

console.log('All mocked tracker checks passed.');
