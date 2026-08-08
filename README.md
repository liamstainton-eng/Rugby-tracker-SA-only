# Mukuru Rugby Fixture Tracker

A minimal bound Google Apps Script that loads upcoming weekend fixtures for the Springboks, Bulls, Sharks, Stormers and Lions into one Google Sheet tab named `Fixtures`.

The script keeps matches whose kickoff is Friday, Saturday or Sunday in `Europe/London`, shows UK and South African kickoff times, and replaces the managed fixture data only after every API request and response validation succeeds. Fixture IDs are deduplicated. Other spreadsheet tabs are not read or changed.

## Install (about five minutes)

1. Create a new Google Sheet.
2. In the Sheet, choose **Extensions → Apps Script**.
3. Replace the contents of `Code.gs` with this repository's `Code.gs`.
4. In Apps Script, open **Project Settings**, enable **Show "appsscript.json" manifest file in editor**, open `appsscript.json`, and replace it with this repository's manifest.
5. Still in **Project Settings**, under **Script Properties**, add a property named `RUGBY_API_KEY` and paste the API-Rugby key as its value. Never put the key in the code or Sheet.
6. Select `refreshFixtures` in the function dropdown and click **Run**.
7. Approve the requested Google permissions. The script needs access only to the current spreadsheet, outbound API requests, its triggers, and its custom menu.
8. Return to the Sheet and reload it. The **Rugby Tracker** menu will contain **Refresh fixtures** and **Install weekly refresh**.
9. Optionally choose **Rugby Tracker → Install weekly refresh**. This replaces any existing tracker refresh trigger with one Monday-morning trigger in UK time.

The first successful refresh discovers and caches the five API team IDs in Script Properties, then requests fixtures. It uses at most 20 API requests: five discovery calls plus 15 fixture calls (five teams across the previous, current and next season). Normal weekly refreshes use the cached IDs and make 15 calls. Reinstalling or editing the source does not expose the API key.

## Behaviour and safety

- `Fixtures` is the only managed tab.
- The columns are: Fixture ID, Date, Day, Competition, Home Team, Away Team, UK Kickoff, South African Kickoff, Stadium, City, Status and Last Updated.
- API authentication is sent only in the `x-apisports-key` request header.
- Credentials are never written to source, logs or cells.
- If any discovery or fixture request fails, returns an API error, or has an unexpected schema, the existing Sheet remains unchanged.
- Team discovery accepts only controlled exact aliases. An ambiguous result stops the refresh rather than selecting a guessed ID.
- The UK kickoff includes the correct `GMT` or `BST` label. South African time uses `Africa/Johannesburg`.
- Each refresh represents the current upcoming weekend-fixture set, so completed fixtures naturally leave the tab; postponed or cancelled future records remain when returned by the API with a future kickoff.

API endpoint contracts were checked against the API-Sports Rugby v1 documentation (`/teams` and `/games`). The public documentation is JavaScript-protected, so the script also validates the documented `errors`/`response` envelope and required fixture fields at runtime before writing anything: <https://api-sports.io/documentation/rugby/v1>

## Mocked checks

The checks use no network and no credentials. With Node.js installed, run:

```powershell
node tests/run-tests.js
```

A live API refresh cannot be tested from this repository because the key belongs only in Apps Script Properties. Run the first controlled refresh after completing the installation steps above.
