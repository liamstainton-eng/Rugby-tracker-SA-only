# Lightweight Rugby Fixture Tracker

A small Google Apps Script that collects upcoming weekend fixtures involving the Springboks, Bulls, Sharks, Stormers, and Lions. It writes one automatically managed tab named `Fixtures` and refreshes it without duplicate fixture IDs.

The script uses the official API-Rugby endpoints:

- `GET /teams?search=...` to identify and cache the five official team IDs.
- `GET /games?team=...&timezone=UTC` to retrieve fixtures for each team.

The API key is sent only in the `x-apisports-key` request header. It is never stored in the source code or Sheet.

## Set up the tracker

1. Create a new Google Sheet.
2. In the Sheet, open **Extensions → Apps Script**.
3. Replace the contents of `Code.gs` with the supplied [`Code.gs`](./Code.gs).
4. In Apps Script, open **Project Settings**, enable **Show `appsscript.json` manifest file in editor**, and replace its contents with the supplied [`appsscript.json`](./appsscript.json).
5. Still in **Project Settings**, add a Script Property named `RUGBY_API_KEY` and paste the API-Rugby key as its value.
6. Select `refreshFixtures` in the function list and click **Run**.
7. Approve the requested Google Sheets, external-request, and trigger-management permissions.
8. Return to the Sheet. A tab named `Fixtures` will contain the qualifying fixtures.

The first refresh uses the `/teams` endpoint to identify the five teams. Their IDs are cached in a non-secret Script Property named `RUGBY_TEAM_IDS_JSON`, so later refreshes normally need only five API calls.

## Refresh and weekly schedule

Reload the Sheet to see the **Rugby Tracker** menu.

- **Refresh fixtures** runs an immediate refresh.
- **Install weekly refresh** removes duplicate tracker triggers and installs one Monday-morning refresh using the `Europe/London` project timezone.

Google may choose a consistent time within the selected 08:00–09:00 hour rather than firing at an exact minute.

## Behaviour

- Only fixtures whose UK-local kickoff falls on Friday, Saturday, or Sunday are written.
- Past fixtures are excluded.
- Fixture ID is the de-duplication key, including matches returned for two tracked teams.
- The existing `Fixtures` data is not touched until all API requests and response checks succeed.
- A missing key, failed request, ambiguous team search, invalid JSON, or malformed fixture leaves existing Sheet data unchanged.
- API-Rugby's documented `/games` response does not include a fixture-specific venue. `Stadium` and `City` therefore remain blank unless those fields are added to a future response; the tracker does not guess a home ground.

## Mocked checks

With Node.js installed, run:

```powershell
node Code.test.js
```

The checks use no API key and make no network requests.
