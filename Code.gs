/**
 * Lightweight South African rugby fixture tracker.
 *
 * @OnlyCurrentDoc
 */

const TRACKER_CONFIG_ = Object.freeze({
  apiBaseUrl: 'https://v1.rugby.api-sports.io',
  apiKeyProperty: 'RUGBY_API_KEY',
  teamIdsProperty: 'RUGBY_TEAM_IDS_JSON',
  sheetName: 'Fixtures',
  ukTimeZone: 'Europe/London',
  southAfricaTimeZone: 'Africa/Johannesburg',
  weeklyHour: 8,
  headers: Object.freeze([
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
  ]),
  teams: Object.freeze([
    Object.freeze({
      key: 'springboks',
      search: 'South Africa',
      aliases: Object.freeze(['South Africa', 'Springboks']),
      national: true,
    }),
    Object.freeze({
      key: 'bulls',
      search: 'Bulls',
      aliases: Object.freeze(['Bulls', 'Vodacom Bulls', 'Blue Bulls']),
      national: false,
    }),
    Object.freeze({
      key: 'sharks',
      search: 'Sharks',
      aliases: Object.freeze(['Sharks', 'Cell C Sharks', 'Hollywoodbets Sharks']),
      national: false,
    }),
    Object.freeze({
      key: 'stormers',
      search: 'Stormers',
      aliases: Object.freeze(['Stormers', 'DHL Stormers']),
      national: false,
    }),
    Object.freeze({
      key: 'lions',
      search: 'Lions',
      aliases: Object.freeze(['Lions', 'Emirates Lions', 'Golden Lions']),
      national: false,
    }),
  ]),
});

/** Adds the two tracker commands to the bound spreadsheet. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Rugby Tracker')
    .addItem('Refresh fixtures', 'refreshFixtures')
    .addItem('Install weekly refresh', 'installWeeklyRefresh')
    .addToUi();
}

/**
 * Fetches weekend fixtures for the five tracked teams and replaces the
 * generated Fixtures data only after every API request has succeeded.
 */
function refreshFixtures() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    throw new Error('A fixture refresh is already running. Try again shortly.');
  }

  try {
    const properties = PropertiesService.getScriptProperties();
    const apiKey = properties.getProperty(TRACKER_CONFIG_.apiKeyProperty);
    if (!apiKey) {
      throw new Error(
        'RUGBY_API_KEY is missing. Add it in Apps Script Project Settings > Script Properties.'
      );
    }

    const teamIds = getTrackedTeamIds_(apiKey, properties);
    const games = [];

    TRACKER_CONFIG_.teams.forEach(function (team) {
      const envelope = apiGet_('/games', { team: teamIds[team.key], timezone: 'UTC' }, apiKey);
      envelope.response.forEach(function (game) {
        games.push(game);
      });
    });

    const rows = buildFixtureRows_(games, new Date());
    writeFixtureRows_(rows);
  } catch (error) {
    throw new Error(safeErrorMessage_(error));
  } finally {
    lock.releaseLock();
  }
}

/** Installs one Monday morning trigger, replacing duplicates if necessary. */
function installWeeklyRefresh() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'refreshFixtures') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('refreshFixtures')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(TRACKER_CONFIG_.weeklyHour)
    .create();

  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Weekly refresh installed for Monday mornings (Europe/London).',
    'Rugby Tracker',
    5
  );
}

/** Resolves and caches the official API-Rugby team IDs. */
function getTrackedTeamIds_(apiKey, properties) {
  const cached = properties.getProperty(TRACKER_CONFIG_.teamIdsProperty);
  if (cached) {
    try {
      const parsed = JSON.parse(cached);
      if (hasAllTeamIds_(parsed)) {
        return parsed;
      }
    } catch (ignored) {
      // An invalid cache is safely replaced after successful discovery.
    }
  }

  const discovered = {};
  TRACKER_CONFIG_.teams.forEach(function (team) {
    const envelope = apiGet_('/teams', { search: team.search }, apiKey);
    const candidates = envelope.response.filter(function (candidate) {
      return isExpectedTeamCandidate_(candidate, team);
    });

    if (candidates.length !== 1) {
      throw new Error(
        'Could not uniquely identify ' + team.search + ' in API-Rugby. No fixture data was changed.'
      );
    }

    discovered[team.key] = candidates[0].id;
  });

  properties.setProperty(TRACKER_CONFIG_.teamIdsProperty, JSON.stringify(discovered));
  return discovered;
}

function hasAllTeamIds_(value) {
  return (
    value &&
    TRACKER_CONFIG_.teams.every(function (team) {
      return Number.isInteger(Number(value[team.key])) && Number(value[team.key]) > 0;
    })
  );
}

function isExpectedTeamCandidate_(candidate, definition) {
  if (!candidate || !Number.isInteger(Number(candidate.id)) || !candidate.name) {
    return false;
  }

  const allowedNames = definition.aliases.map(normaliseName_);
  const candidateCountry = normaliseName_(
    candidate.country && candidate.country.name ? candidate.country.name : ''
  );

  return (
    allowedNames.indexOf(normaliseName_(candidate.name)) !== -1 &&
    Boolean(candidate.national) === definition.national &&
    candidateCountry === 'southafrica'
  );
}

function normaliseName_(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

/** Makes one authenticated API request and validates the common envelope. */
function apiGet_(path, query, apiKey) {
  const queryString = Object.keys(query)
    .map(function (key) {
      return encodeURIComponent(key) + '=' + encodeURIComponent(query[key]);
    })
    .join('&');
  const url = TRACKER_CONFIG_.apiBaseUrl + path + '?' + queryString;
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { 'x-apisports-key': apiKey },
    muteHttpExceptions: true,
  });
  const statusCode = response.getResponseCode();

  if (statusCode < 200 || statusCode >= 300) {
    throw new Error('API-Rugby request failed with HTTP ' + statusCode + '. No fixture data was changed.');
  }

  let payload;
  try {
    payload = JSON.parse(response.getContentText());
  } catch (ignored) {
    throw new Error('API-Rugby returned invalid JSON. No fixture data was changed.');
  }

  const errors = payload && payload.errors;
  const hasErrors = Array.isArray(errors)
    ? errors.length > 0
    : Boolean(errors && typeof errors === 'object' && Object.keys(errors).length);

  if (!payload || hasErrors || !Array.isArray(payload.response)) {
    throw new Error('API-Rugby returned an invalid response. No fixture data was changed.');
  }

  return payload;
}

/** Normalises, filters, sorts, and de-duplicates fixtures by ID. */
function buildFixtureRows_(games, now) {
  const byFixtureId = {};
  const updatedAt = Utilities.formatDate(now, 'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");

  games.forEach(function (game) {
    const normalised = normaliseGame_(game, updatedAt);
    if (!normalised || normalised.kickoff.getTime() < now.getTime()) {
      return;
    }
    if (!isWeekendInUk_(normalised.kickoff)) {
      return;
    }
    byFixtureId[String(normalised.fixtureId)] = normalised;
  });

  return Object.keys(byFixtureId)
    .map(function (fixtureId) {
      return byFixtureId[fixtureId];
    })
    .sort(function (left, right) {
      return left.kickoff.getTime() - right.kickoff.getTime();
    })
    .map(function (fixture) {
      return fixture.row;
    });
}

function normaliseGame_(game, updatedAt) {
  if (
    !game ||
    !Number.isInteger(Number(game.id)) ||
    !game.teams ||
    !game.teams.home ||
    !game.teams.away ||
    !game.teams.home.name ||
    !game.teams.away.name ||
    !game.league ||
    !game.league.name ||
    !game.status ||
    !(game.status.long || game.status.short)
  ) {
    throw new Error('API-Rugby returned a malformed fixture. No fixture data was changed.');
  }

  const kickoff = game.timestamp
    ? new Date(Number(game.timestamp) * 1000)
    : new Date(game.date);
  if (Number.isNaN(kickoff.getTime())) {
    throw new Error('API-Rugby returned an invalid kickoff. No fixture data was changed.');
  }

  const ukDateKey = Utilities.formatDate(kickoff, TRACKER_CONFIG_.ukTimeZone, 'yyyy-MM-dd');
  const dayIndex = new Date(ukDateKey + 'T12:00:00Z').getUTCDay();
  const dayName = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'][
    dayIndex
  ];
  const venue = game.venue || game.arena || {};
  const city = venue.city || venue.location || '';
  const status = game.status.long || game.status.short;

  return {
    fixtureId: Number(game.id),
    kickoff: kickoff,
    row: [
      Number(game.id),
      Utilities.formatDate(kickoff, TRACKER_CONFIG_.ukTimeZone, 'dd/MM/yyyy'),
      dayName,
      game.league.name,
      game.teams.home.name,
      game.teams.away.name,
      Utilities.formatDate(kickoff, TRACKER_CONFIG_.ukTimeZone, 'dd/MM/yyyy HH:mm'),
      Utilities.formatDate(kickoff, TRACKER_CONFIG_.southAfricaTimeZone, 'dd/MM/yyyy HH:mm'),
      venue.name || '',
      city,
      status,
      updatedAt,
    ],
  };
}

function isWeekendInUk_(date) {
  const ukDateKey = Utilities.formatDate(date, TRACKER_CONFIG_.ukTimeZone, 'yyyy-MM-dd');
  const day = new Date(ukDateKey + 'T12:00:00Z').getUTCDay();
  return day === 5 || day === 6 || day === 0;
}

/** Replaces the generated tab contents in one batch after fetching succeeds. */
function writeFixtureRows_(rows) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(TRACKER_CONFIG_.sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(TRACKER_CONFIG_.sheetName);
  }

  sheet.clearContents();
  const values = [TRACKER_CONFIG_.headers.slice()].concat(rows);
  sheet.getRange(1, 1, values.length, TRACKER_CONFIG_.headers.length).setValues(values);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, TRACKER_CONFIG_.headers.length).setFontWeight('bold');
  sheet.autoResizeColumns(1, TRACKER_CONFIG_.headers.length);
}

/** Keeps automatically recorded exception text free of secrets and response bodies. */
function safeErrorMessage_(error) {
  const message = error && error.message ? String(error.message) : 'Fixture refresh failed.';
  return message
    .replace(/x-apisports-key\s*[:=]\s*[^\s,;]+/gi, 'x-apisports-key=[redacted]')
    .replace(/RUGBY_API_KEY\s*[:=]\s*[^\s,;]+/gi, 'RUGBY_API_KEY=[redacted]');
}
