# Record Check

Compare a **records file** (for example a monthly report) with a **reference file** (for example an export from the case
management system) and get a prioritised list of data problems: duplicate IDs, one ID used for different people,
mismatched names and dates of birth, and people in one file but not the other.

Everything runs in the browser, on the computer that opens the page. **No data is uploaded, sent or saved.**

## Use it

1. Open `record-check.html` in Edge or Chrome (double-click it, or open it from the team's GitHub Pages site).
2. Drop in the records file and, optionally, the reference file (`.xlsx`, `.xls` or `.csv`).
3. Check the column matches. The page guesses them from the headings and remembers your choices for next time.
4. Select **Check the records**, review the results, and download them as Excel or CSV.

To share the column choices with your team, open **Save these settings** and download a settings file. Others can open it
on their copy of the page.

## Checks and priority

Issues are sorted by priority. Filled-in UIDs are always last.

| Priority | Code | Check |
|---|---|---|
| 1 Stays | 1a | Same UID (entered, or filled in from another row) on more than one record in a start month; "DATES OVERLAP" when the stays overlap |
| | 1b | Overlapping stays for the same UID (after filling in missing UIDs) |
| 2 Identity | 2a | Same UID with a different name or date of birth |
| | 2b | Same name and DOB (score at least the setting, DOB score at least 0.85) entered with different UIDs |
| | 2c | Similar names (possible misspellings) whose UIDs differ or are missing |
| | 2d | The reference file has this person, by name, under a different UID |
| | 2e | The reference file has a different name for the UID |
| | 2f | The reference file has a different DOB for the UID |
| 3 Household | 3 | No UID but household 1 or more, or a UID but household below 1 |
| 4 Coverage | 4a | UID only in the reference file (by default only records inside the records file's date range) |
| | 4b | UID only in the records file, and the reference file has no one by that name |
| | 4c | No UID in the records file: shows the reference file's UID when the person is found by name |
| 5 Names | 5 | Name mismatch, possible misspelling (score at least the setting) |
| 6 Demographics | 6a-6d | Same name with a different DOB, gender, veteran or disability status |
| 7 Other | 7 | A missing UID could not be filled in because the matching rows carry different UIDs |
| 8 Filled in | 8 | A missing UID was filled in from another row (shown last) |

Codes changed in version 1.1. Stays (1a, 1b) were already 1a and 1b. Everything else moved: old 1c-1h are now 2a-2f,
and old 2 to 7 are now 3 to 8. Saved settings are converted automatically. The Power BI report still uses the old codes.

**Filling in missing UIDs** looks for rows that have a UID, in this order, and stops at the first that matches:
1 first + last + DOB, 2 first/last swapped + DOB, 3 first + last, 4 first/last swapped.
If that step finds more than one UID, nothing is filled in (check 6).

**Name keys** are upper case, with punctuation other than hyphens removed and spaces tidied.
"Sullivan McDonald" and "Sullivan-McDonald" are treated as different names.

**Score (0-100)**: name similarity (Jaro-Winkler, best of direct and first/last swapped). At 0.75 or below it scores 0,
and 1.0 scores 100. The result is multiplied by 60% when the DOBs are unrelated, up to 100% when they are the same.
DOB closeness: same = 1; year off by one, or day and month swapped = 0.85; one part differs = 0.7; same birthday,
different year = 0.6; missing = 0.5.
**Same name, dates of birth far apart:** when two rows have the same or similar name but birth dates more than 10 years apart
(a setting) with nothing in common (not a year off, not day and month swapped, no shared part), the pair is still flagged
but its score is halved, so it can be reviewed as a possible typo or filtered out. Such rows are not used to fill in a
missing UID or to find someone by name only. A wrong year with the same birthday counts as a likely typo and keeps
its full score.

Name pairs are compared only when the two rows share a date of birth or the same pair of initials (either order).
Pairs scoring 0 are not kept.

Row numbers are the row numbers in the spreadsheet, so you can go straight to the row.

## For IT and security reviewers

- **One static HTML file.** There is nothing to install and no executable, macro, browser extension or server.
- **No network access.** The page sets a Content Security Policy (`default-src 'none'; connect-src 'none'`), so the browser
  blocks any request to any server, including this site's own. No fonts, scripts, images or analytics are loaded from
  anywhere: everything is inside the file.
- **Files are read locally** with the browser's File API. Results are downloaded with the browser's normal download.
- **Storage:** only settings (column headings chosen, file labels, options) are kept in the browser's `localStorage`. No
  file contents are ever stored. **Forget saved settings** clears them.
- **Third-party code:** SheetJS Community Edition 0.18.5 (Apache License 2.0), included unchanged in `lib/` and inlined
  into the page. See `lib/xlsx-LICENSE.txt`.
- **Source:** the readable source is in `src/`. `record-check.html` is built from it with `node build.js`, and anyone
  can rebuild it and compare.

If your organisation blocks opening downloaded HTML files, use one of the options below.

## Sharing it

- **GitHub Pages (simplest for users):** in the repository settings, turn on Pages from the default branch. People then
  open `https://<your-org>.github.io/<repo>/`. The files must be at the top of the repository (not in a subfolder): `index.html` is the same page as `record-check.html` so the site opens straight into the tool, and `.nojekyll` stops GitHub from turning the README into the home page. For an internal repository, Pages can be limited to
  members of your organisation (GitHub Enterprise Cloud).
- **Download:** people download `record-check.html` from the repository and open it. Windows may mark downloaded files.
  The page still works because it makes no network requests.
- **SharePoint or a network share:** copy `record-check.html` there and open it in the browser.

## Develop

Needs Node.js 18 or later and no packages.

```
node build.js            # builds record-check.html (and the identical index.html) from src/ and lib/
npm test                 # engine checks with made-up data (+ a Power BI parity check when private samples exist)
node tests/load.js       # speed check with made-up data (20,000 x 60,000 rows by default)
node tests/serve.js      # local server for browser checks: http://localhost:8765/
```

| File | What it is |
|---|---|
| `src/engine.js` | Every check, no page code. Runs in the browser and in Node |
| `src/ui.js` | The page: files, column matching, settings, results, downloads |
| `src/styles.css` | APM design tokens and components |
| `src/page.html` | Page template; `build.js` fills in the parts |
| `src/brand/apm-logo.png` | Logo |
| `lib/` | SheetJS and its licence |
| `tests/` | Engine tests, parity test, load test, local server |

**Never commit real client data.** `samples/` and spreadsheet files are git-ignored. Use made-up data in tests.
