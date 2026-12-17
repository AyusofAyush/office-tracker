# Track: project context

A personal tracker for office attendance (WFO), habits and hours. A static page talks to a Google Sheet
through an Apps Script Web app. One owner, a few allowed Google accounts, used mostly on a phone.
`README.md` has the full rules, the Sheet layout and the setup steps. This file covers what to know before changing code.

## This repo is public
Never add any of these to a file, commit message or example:
- real emails, names or the site's domain (use `your-email@example.com` and `tracker.example.com`)
- an OAuth client ID, client secret, token, Sheet link or anything from the real Sheet
- a `CNAME` file, or mentions of the owner's other projects

`API_URL` in `index.html` is the one real value, and it's meant to be there. Real emails and the client ID live only in
the Sheet's Settings tab (B2, B3). The copy of `Code.gs` in Apps Script may hold real emails: never copy it back here.

The owner commits, pushes and deploys. Don't do any of these unless asked.

## Files
| File | Role |
| --- | --- |
| `logic.js` | `TrackLogic`: dates, targets, hours, validation, insights. Pure functions, no DOM or Sheet calls. The page loads it, and a copy is pasted into Apps Script as `Logic.gs`. |
| `apps-script/Code.gs` | The API and everything that touches the Sheet: setup, month tabs, freezing, sign-in check, audit. |
| `index.html` | The whole page: CSS, markup and JS. `Remote` calls the API; `Mock` is the demo backend in localStorage. |
| `robots.txt` | Blocks all crawlers. |

No build step, framework, package manager or dependencies. Keep it that way. The only outside scripts and styles are
Google sign-in and Google Fonts.

`logic.js` must run in both browsers and Apps Script: follow its existing `var` / `function` style.

## Rules that must hold
Decided by the owner. Ask before changing any of them.

**Privacy and access**
- `GET` is public and read-only. It returns only `{ok, clientId, month: {label, attended, required, perWeek, left}}`, for the current month.
  Never expose leave, holidays, plans, credits, hours, habits, dates, past months or emails.
- Every `POST` needs a Google ID token. `verify_()` checks it with Google, then its client ID, issuer, expiry and
  verified email against `ALLOWED_EMAILS`. There's no client secret, and none is needed.
- The page can't change the allowed emails or the client ID.
- The audit columns (`Added by`, `Last edited by`, `Last edited at`) come from the verified token, never from the request.

**Data safety**
- Only days in the current IST month can be written, upcoming ones included. The server enforces this; the page only mirrors it.
- Months that have ended are read-only, even for the owner. Their summary is stored once (`Frozen = Yes`) and never recomputed.
- Removing a category, field or option only switches it off. Days already marked keep it and still count.
- Names of categories and fields never change once created, because month tabs refer to them by name.
- No reset, wipe or bulk-delete buttons.
- `setup()` must stay safe to run again. It adds what's missing and never overwrites data or real emails.

**Attendance**
- Working days = Mon–Fri, minus weekdays marked Holiday or Leave. Required = `ceil(working days × perWeek ÷ 5)`, judged monthly.
- Attended = WFO days + WFO Credit days. Credits are capped at 5 per calendar quarter (Jan–Mar, Apr–Jun, Jul–Sep, Oct–Dec) and don't carry over.
- An upcoming Holiday or Leave lowers the target at once. Any other upcoming mark is only a plan until its day arrives.
- There's no built-in holiday calendar.

**Hours**
- Estimates. A day never exceeds 24 h: extra time comes out of family, then study, then work.
- Sleep is 7 h by default, and a category can have its own. Mid-month changes recalculate the current month only.

**Page**
- Tapping a date opens the day window: a bottom sheet on phones, a centred dialog on larger screens. Each tap saves.
- All configuration sits in one Settings section, last on the page. No add or edit buttons among the marking controls.
- The new-category form asks for a name and hours, not a type.
- Signed out: the month card, then a random animation and the sign-in button.

## How the code works
- **The Sheet is the source of truth.** Every request reads Settings, Categories and Fields fresh, and finds columns by
  header name. Use `colOf_`, `rowByName_` and `records_`, not fixed column numbers. Settings is the exception: key in A, value in B.
- **Dates** are `YYYY-MM-DD` strings in IST. Use `istToday()` and the other helpers in `logic.js`, never local-time `Date` methods.
  Month tabs are named like `Dec26`.
- **Month tabs** are created by `ensureMonth_` on the first signed-in request of a new month (or by the optional trigger).
  `syncMonth_` only adds columns.
- **Write text with `setText_`.** `setValue()` turns `12/5` into a date and `=x` into a formula.
- **Writes run inside `withLock_`**, which also reads the config, so two quick changes can't overwrite each other.
- **Saving on the page** updates the screen at once, queues saves one after another, and undoes a failed one (`setCell`).
  Settings changes go through `changeConfig`.
- **Clicks** are handled in one listener through `data-act`. Put any user text through `esc()` before adding it to HTML.
- **POSTs use `text/plain`** on purpose, to avoid a CORS preflight that Apps Script can't answer.

## Common changes
**New API action:** add its validation to `logic.js` (and export it), a `case` in `handle_` in `Code.gs`, the same `case` in
`Mock`, then the page code. An action that changes config must start with `add`, `update`, `remove` or `set`: that prefix is what
freezes a month that just ended before the change applies.

**New setting:** `DEFAULT_SETTINGS`, `settingsOf` and `validateSettings` in `logic.js`; the rows in `setup()` and `clientConfig_` in
`Code.gs`; `settingsCard` in `index.html`.

**New column in a config tab:** add it to the `*_HEAD` list, `readConfig_` and `categoryRow_` / `fieldRow_`. Existing Sheets must
keep working: a missing column reads as blank, and `setup()` adds it at the end.

**New default category, field or option:** usually not a code change. The owner adds it in Settings. The defaults in `logic.js` only
fill a brand-new Sheet.

**New category type:** `TYPES`, `TYPE_INFO` and `computeMonth` in `logic.js`; `TYPE_CLASS`, `TYPE_ABBR` and the `t-…` colours in `index.html`.

Keep `Mock` in step with `Code.gs`, or the demo stops being a fair test. Update `README.md` when a rule or setup step changes.

## Checking a change
There's no test suite in the repo. At least:

```bash
node --check logic.js
cp apps-script/Code.gs "$TMPDIR/Code.js" && node --check "$TMPDIR/Code.js"
python3 -m http.server 8000
```

- Open `http://localhost:8000/?mock` for the demo. It never touches the real Sheet. Add `&today=2027-01-02` to test a new month.
- **Without `?mock`, the page uses the real Sheet.** Don't save test data there.
- Check signed out and signed in, phone (about 390 px), tablet and desktop widths, and light and dark themes.
- `logic.js` loads in Node with `require('./logic.js')`, which makes rules easy to test directly.
- For `Code.gs`, test with stand-ins for the Google services, or in a separate test Sheet.
- Before a commit, search for personal details: `grep -rnE "@gmail|googleusercontent\.com" . --exclude-dir=.git`.
  Only the generic mentions of `.apps.googleusercontent.com` should show up.

## Deploying (done by the owner)
- **`index.html` changed:** upload the page again.
- **`logic.js` changed:** upload the page **and** paste it into `Logic.gs`, then publish a new version. Both copies must match.
- **`Code.gs` changed:** paste it into Apps Script, put the real emails back in `ALLOWED_EMAILS_START` there (optional once B3 is
  filled), then **Deploy → Manage deployments → Edit → New version**. This keeps the same URL; a new deployment changes it.

Always say which of these a change needs.

## Writing
Text on the page and in the README is plain, short and friendly. Comments explain why, not what.
