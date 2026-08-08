/** @OnlyCurrentDoc */

var RUGBY_TRACKER = Object.freeze({
  apiBaseUrl: 'https://v1.rugby.api-sports.io',
  apiKeyProperty: 'RUGBY_API_KEY',
  teamIdsProperty: 'RUGBY_TEAM_IDS_V1',
  sheetName: 'Fixtures',
  ukTimeZone: 'Europe/London',
  saTimeZone: 'Africa/Johannesburg',
  headers: [
    'Fixture ID', 'Date', 'Day', 'Competition', 'Home Team', 'Away Team',
    'UK Kickoff', 'South African Kickoff', 'Stadium', 'City', 'Status',
    'Last Updated'
  ],
  teams: [
    { key: 'springboks', search: 'South Africa', aliases: ['South Africa', 'Springboks'] },
    { key: 'bulls', search: 'Bulls', aliases: ['Bulls', 'Vodacom Bulls', 'Blue Bulls'] },
    { key: 'sharks', search: 'Sharks', aliases: ['Sharks', 'The Sharks', 'Hollywoodbets Sharks'] },
    { key: 'stormers', search: 'Stormers', aliases: ['Stormers', 'DHL Stormers'] },
    { key: 'lions', search: 'Lions', aliases: ['Lions', 'Emirates Lions', 'Golden Lions'] }
  ]
});

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Rugby Tracker')
    .addItem('Refresh fixtures', 'refreshFixtures')
    .addItem('Install weekly refresh', 'installWeeklyRefresh')
    .addToUi();
}

function refreshFixtures() {
  var apiKey = PropertiesService.getScriptProperties().getProperty(RUGBY_TRACKER.apiKeyProperty);
  if (!apiKey) {
    throw new Error('RUGBY_API_KEY is missing from Apps Script Properties.');
  }

  // Complete every API request and validation before opening or changing the sheet.
  var teamIds = getOrDiscoverTeamIds_(apiKey);
  var now = new Date();
  var games = fetchUpcomingGames_(apiKey, teamIds, now);
  var fixtures = buildFixtureRows_(games, now);
  replaceFixtureSheet_(fixtures);

  SpreadsheetApp.getActive().toast(
    fixtures.length + ' weekend fixtures loaded.',
    'Rugby Tracker',
    5
  );
}

function installWeeklyRefresh() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'refreshFixtures') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('refreshFixtures')
    .timeBased()
    .inTimezone(RUGBY_TRACKER.ukTimeZone)
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(7)
    .create();

  SpreadsheetApp.getActive().toast(
    'Weekly refresh installed for Monday mornings (UK time).',
    'Rugby Tracker',
    5
  );
}

function getOrDiscoverTeamIds_(apiKey) {
  var properties = PropertiesService.getScriptProperties();
  var cached = parseTeamCache_(properties.getProperty(RUGBY_TRACKER.teamIdsProperty));
  if (cached) {
    return cached;
  }

  var discovered = {};
  RUGBY_TRACKER.teams.forEach(function (team) {
    var response = apiGet_('/teams', { search: team.search }, apiKey);
    var matches = uniqueTeamMatches_(response, team.aliases);
    if (matches.length !== 1) {
      throw new Error(
        'Could not identify exactly one API team for ' + team.search +
        '. No sheet data was changed.'
      );
    }
    discovered[team.key] = matches[0].id;
  });

  properties.setProperty(RUGBY_TRACKER.teamIdsProperty, JSON.stringify(discovered));
  return discovered;
}

function parseTeamCache_(value) {
  if (!value) {
    return null;
  }

  try {
    var parsed = JSON.parse(value);
    var valid = RUGBY_TRACKER.teams.every(function (team) {
      return Number.isInteger(Number(parsed[team.key])) && Number(parsed[team.key]) > 0;
    });
    if (!valid) {
      return null;
    }

    var result = {};
    RUGBY_TRACKER.teams.forEach(function (team) {
      result[team.key] = Number(parsed[team.key]);
    });
    return result;
  } catch (error) {
    return null;
  }
}

function uniqueTeamMatches_(items, aliases) {
  var accepted = {};
  aliases.forEach(function (alias) {
    accepted[normaliseName_(alias)] = true;
  });

  var byId = {};
  items.forEach(function (item) {
    var team = item && item.team ? item.team : item;
    var id = team && Number(team.id);
    var name = team && String(team.name || '').trim();
    if (Number.isInteger(id) && id > 0 && accepted[normaliseName_(name)]) {
      byId[id] = { id: id, name: name };
    }
  });

  return Object.keys(byId).map(function (id) { return byId[id]; });
}

function fetchUpcomingGames_(apiKey, teamIds, now) {
  var currentYear = Number(Utilities.formatDate(now, 'UTC', 'yyyy'));
  var seasons = [currentYear - 1, currentYear, currentYear + 1];
  var gamesById = {};

  RUGBY_TRACKER.teams.forEach(function (team) {
    seasons.forEach(function (season) {
      var response = apiGet_('/games', {
        team: teamIds[team.key],
        season: season,
        timezone: 'UTC'
      }, apiKey);

      response.forEach(function (rawGame) {
        var game = normaliseGame_(rawGame);
        if (game.kickoff.getTime() >= now.getTime()) {
          gamesById[String(game.id)] = game;
        }
      });
    });
  });

  return Object.keys(gamesById).map(function (id) { return gamesById[id]; });
}

function apiGet_(path, parameters, apiKey) {
  var query = Object.keys(parameters).map(function (key) {
    return encodeURIComponent(key) + '=' + encodeURIComponent(parameters[key]);
  }).join('&');

  var response;
  try {
    response = UrlFetchApp.fetch(RUGBY_TRACKER.apiBaseUrl + path + '?' + query, {
      method: 'get',
      headers: { 'x-apisports-key': apiKey },
      muteHttpExceptions: true
    });
  } catch (error) {
    throw new Error('API-Rugby could not be reached. No sheet data was changed.');
  }

  var statusCode = response.getResponseCode();
  if (statusCode < 200 || statusCode >= 300) {
    throw new Error('API-Rugby returned HTTP ' + statusCode + '. No sheet data was changed.');
  }

  var payload;
  try {
    payload = JSON.parse(response.getContentText());
  } catch (error) {
    throw new Error('API-Rugby returned invalid JSON. No sheet data was changed.');
  }

  if (!payload || hasApiErrors_(payload.errors) || !Array.isArray(payload.response)) {
    throw new Error('API-Rugby returned an unexpected response. No sheet data was changed.');
  }
  return payload.response;
}

function hasApiErrors_(errors) {
  if (!errors) {
    return false;
  }
  if (Array.isArray(errors)) {
    return errors.length > 0;
  }
  if (typeof errors === 'object') {
    return Object.keys(errors).length > 0;
  }
  return Boolean(errors);
}

function normaliseGame_(raw) {
  if (!raw || typeof raw !== 'object') {
    throw new Error('A fixture had an unexpected schema. No sheet data was changed.');
  }

  var game = raw.game || raw;
  var fixture = raw.fixture || {};
  var teams = raw.teams || game.teams || {};
  var league = raw.league || game.league || {};
  var venue = raw.venue || game.venue || fixture.venue || {};
  var status = raw.status || game.status || fixture.status || '';
  var id = Number(game.id || fixture.id);
  var timestamp = Number(game.timestamp || fixture.timestamp);
  var kickoff = timestamp > 0 ? new Date(timestamp * 1000) : new Date(game.date || fixture.date || raw.date);
  var homeName = teams.home && String(teams.home.name || '').trim();
  var awayName = teams.away && String(teams.away.name || '').trim();
  var competition = String(league.name || '').trim();

  if (!Number.isInteger(id) || id <= 0 || isNaN(kickoff.getTime()) || !homeName || !awayName || !competition) {
    throw new Error('A fixture had an unexpected schema. No sheet data was changed.');
  }

  return {
    id: id,
    kickoff: kickoff,
    competition: competition,
    home: homeName,
    away: awayName,
    stadium: String(venue.name || venue.stadium || '').trim(),
    city: String(venue.city || '').trim(),
    status: normaliseStatus_(status)
  };
}

function normaliseStatus_(status) {
  if (status && typeof status === 'object') {
    return String(status.long || status.short || '').trim();
  }
  return String(status || '').trim();
}

function buildFixtureRows_(games, now) {
  var rowsById = {};
  var updatedAt = Utilities.formatDate(now, 'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");

  games.forEach(function (game) {
    if (!isWeekendInUk_(game.kickoff)) {
      return;
    }

    var ukDate = Utilities.formatDate(game.kickoff, RUGBY_TRACKER.ukTimeZone, 'yyyy-MM-dd');
    var ukDay = Utilities.formatDate(game.kickoff, RUGBY_TRACKER.ukTimeZone, 'EEEE');
    rowsById[String(game.id)] = {
      kickoff: game.kickoff,
      values: [
        String(game.id),
        ukDate,
        ukDay,
        game.competition,
        game.home,
        game.away,
        formatUkKickoff_(game.kickoff),
        Utilities.formatDate(game.kickoff, RUGBY_TRACKER.saTimeZone, 'yyyy-MM-dd HH:mm'),
        game.stadium,
        game.city,
        game.status,
        updatedAt
      ]
    };
  });

  return Object.keys(rowsById)
    .map(function (id) { return rowsById[id]; })
    .sort(function (left, right) { return left.kickoff - right.kickoff; })
    .map(function (row) { return row.values; });
}

function isWeekendInUk_(date) {
  var day = Utilities.formatDate(date, RUGBY_TRACKER.ukTimeZone, 'EEEE');
  return day === 'Friday' || day === 'Saturday' || day === 'Sunday';
}

function formatUkKickoff_(date) {
  var offset = Utilities.formatDate(date, RUGBY_TRACKER.ukTimeZone, 'Z');
  var label = offset === '+0000' ? 'GMT' : offset === '+0100' ? 'BST' : 'UTC' + offset;
  return Utilities.formatDate(date, RUGBY_TRACKER.ukTimeZone, 'yyyy-MM-dd HH:mm') + ' ' + label;
}

function replaceFixtureSheet_(rows) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(RUGBY_TRACKER.sheetName);
  var wasCreated = false;
  var previousValues = null;

  if (!sheet) {
    sheet = spreadsheet.insertSheet(RUGBY_TRACKER.sheetName);
    wasCreated = true;
  } else {
    previousValues = sheet.getDataRange().getValues();
  }

  try {
    if (sheet.getFilter()) {
      sheet.getFilter().remove();
    }
    sheet.clearContents();
    sheet.getRange(1, 1, 1, RUGBY_TRACKER.headers.length).setValues([RUGBY_TRACKER.headers]);
    if (rows.length) {
      sheet.getRange(2, 1, rows.length, RUGBY_TRACKER.headers.length).setValues(rows);
    }
    formatFixtureSheet_(sheet, rows.length);
  } catch (error) {
    try {
      if (wasCreated) {
        spreadsheet.deleteSheet(sheet);
      } else {
        sheet.clearContents();
        if (previousValues && previousValues.length) {
          sheet.getRange(1, 1, previousValues.length, previousValues[0].length).setValues(previousValues);
        }
      }
    } catch (restoreError) {
      // Avoid logging either error because API-related objects must never reach logs.
    }
    throw new Error('The Fixtures tab could not be updated safely.');
  }
}

function formatFixtureSheet_(sheet, rowCount) {
  var columnCount = RUGBY_TRACKER.headers.length;
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, columnCount)
    .setBackground('#123B5D')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  sheet.getRange(1, 1, Math.max(rowCount + 1, 2), columnCount).createFilter();
  sheet.getRange('A:A').setNumberFormat('@');
  sheet.autoResizeColumns(1, columnCount);
  sheet.setColumnWidth(7, 150);
  sheet.setColumnWidth(8, 170);
  sheet.setColumnWidth(9, 170);
  sheet.setColumnWidth(12, 150);
}

function normaliseName_(name) {
  return String(name || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}
