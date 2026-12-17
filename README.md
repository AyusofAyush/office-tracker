# Track

A self-hosted daily tracker for office attendance (WFO), habits and hours. It's a static page
(`index.html`) backed by your own Google Sheet through Apps Script. There's no build step and no server.

- **Mark a day in a few taps.** **Mark today**, or any date on the calendar, opens that day in a modal
  (a bottom sheet on phones). Pick the category, tick what you did, choose topics. Each tap saves
  straight away.
- **One Settings section.** Targets, day categories, fields and their options are all changed in
  **Settings** at the bottom of the page.
- **WFO shortfall.** The target is 3 days a week, checked monthly. Holidays and leave on weekdays
  lower it. The page shows how many more office days you need and whether that's still possible.
- **WFO Credit days** count as office days, up to 5 per calendar quarter. Any beyond that count as
  WFH, and the page flags them.
- **Hours.** Each marked day is split into sleep, work, study & personal work, family & leisure, and
  exercise, estimated from its category and ticks. The rest is shown as unaccounted.
- **Overall averages.** Hours a day across every marked day, with workdays and days off side by side,
  kinds of day, habits per week, topics, and a short list of what stands out.
- **A new tab every month.** The first sign-in of a new IST month creates that month's tab from the
  current fields. Older months are frozen: you can read them but not change them, and their summary
  stays as it was.
- **Private by default.** Without signing in, a visitor sees this month's office days against the target, the
  working days left, a random animation and a sign-in button. Leave, plans, credits, hours, habits, dates and past months are never sent.
  Everything else needs a Google sign-in with an email you've allowed.
- **Audit.** Every save from the page stamps that day's row with **Added by**, **Last edited by** and
  **Last edited at**, using the email Google verified. The day window shows it too.

```
.
├── index.html           # the page (deploy this)
├── robots.txt           # asks crawlers to stay away
├── logic.js             # dates, targets, hours, validation (used by the page and Apps Script)
└── apps-script/Code.gs  # the Sheet API
```

## How it decides things

| | Rule |
| --- | --- |
| Today | The browser's clock, converted to IST (UTC+05:30, no daylight saving). The server checks against its own clock too. |
| Editable days | Any day of the current IST month, upcoming days included. Past and later months are rejected by the server. |
| Upcoming days | A **Holiday** or **Leave** marked ahead lowers the target at once. Any other mark is a plan: it counts toward attendance, hours and habits once its day arrives. |
| Working days | Mon–Fri in the month, minus weekdays marked as a **Holiday** or **Leave** category. There is no built-in holiday calendar, so mark them yourself. |
| Required WFO | `ceil(working days × 3 ÷ 5)`. December 2026: 23 working days, so 14 required. |
| Attended | Days with a **WFO**-type category, plus **WFO Credit** days up to the quarterly limit |
| Hours per marked day | The category's sleep, work, study and family hours, plus any field that adds time (Gym +1 exercise, Deep Work +2 study, Family +2 family, Content Creation +1 study). A field adds its time once a day. |
| 24-hour limit | If that comes to more than 24 h, the extra comes out of family & leisure first, then study, then work. Two hours of study on a holiday are two hours less leisure. |
| Sleep | Each category can have its own. Left at the usual hours (7 by default), it follows the **Usual sleep hours** setting. |
| Changes mid-month | Changing a category's or field's hours recalculates every day of the current month. Finished months keep the numbers they ended with. |

Every category has a **type** (`WFO`, `WFH`, `WFO Credit`, `Holiday`, `Leave`, `Weekend`, `Other`). The type decides how the day counts toward attendance. The category's own hours decide the hours breakdown.

When you add a category on the page, you give it a name and its hours for sleep, work, study, and family & leisure. It has no effect on WFO (type `Other`) unless you choose **Counts as an office day** (`WFO`) or **Day off** (`Leave`, which lowers the target on weekdays). In the Sheet, work and study hours are the *Office h* and *Deep h* columns.

## The Sheet

| Tab | What it holds | Who edits it |
| --- | --- | --- |
| Settings | `GOOGLE_CLIENT_ID`, `ALLOWED_EMAILS`, `WFO_DAYS_PER_WEEK`, `WFO_CREDITS_PER_QUARTER`, `SLEEP_HOURS` | the page's **Settings** for the three targets; only you, in the Sheet, for the client ID and emails |
| Categories | Category, Type, Sleep h (blank = usual), Office h, Deep h, Family h, Active | the page's **Settings**, or you |
| Fields | Field, Type (`tick`/`multi`/`text`), Options, Hours bucket (`office`/`deep`/`family`/`health`), Hours, Active | the page's **Settings**, or you |
| Summary | one row per month; `Frozen = Yes` once the month is over | the script only |
| `Dec26`, `Jan27`, … | one row per day: Date, Day, Day Category, one column per field, and the three audit columns | the page (current month only) |

**Settings, Categories and Fields are the source of truth.** Every request reads them fresh. Each new month's
tab is built from them, and the current month's tab is brought in step when you change something on the page or
next load it. Months that have ended never change.

- **Removing a category, field or option:** choose **Remove** (or **✕** on an option) in Settings. It's no longer
  offered, and new months don't include it. Days already marked keep it and still count. A removed category or field
  moves to a *Removed* list, where you can restore it. In the Sheet, that's its **Active** column.
- **Don't delete or rename a row in the Sheet** while days use it: those days would lose their type and hours. To
  rename something, add the new name and remove the old one.
- **Don't rename the column headers** in Settings, Categories or Fields. The script finds columns by name.
- **Edits made directly in the Sheet** aren't stamped in the audit columns. Use **File → Version history** for those.
- **Past month tabs** have a warning-only protection, so editing them by hand in the Sheet asks you to confirm first.

## Setup (about 15 minutes)

### 1. Create the Sheet and the API
1. Create a new **blank** Google Sheet (<https://sheets.new>) and name it **Track**. You don't need to add any tabs
   or sample data: the script creates them.
2. In that Sheet, open **Extensions → Apps Script**, so the script belongs to it. Replace the default `Code.gs` with `apps-script/Code.gs`.
   Add a second file (**＋ → Script**) named `Logic` and paste in the whole of `logic.js`. Save.
3. Choose `setup` in the function dropdown, click **Run**, and approve the permissions. This creates
   the Settings, Categories, Fields and Summary tabs. Run it **before** typing anything into the Sheet, and
   don't create these tabs yourself. Reload the Sheet to see the **Track** menu.
   The month's tab (for example `Dec26`) is created the first time you sign in on the page.

### 2. Google sign-in (OAuth client ID)
Use a **separate Google Cloud project** for this. The sign-in popup shows the project's consent-screen
name, so a project shared with another app would show that app's branding.

1. In <https://console.cloud.google.com>, create a project named **Track** and select it.
2. Set up the **OAuth consent screen** (Google Auth Platform): External, app name "Track", your email.
   Under **Audience → Test users**, add each email that will sign in, or publish the app. Add no scopes: the page only
   uses basic sign-in.
3. **Clients → Create client → Web application.** Authorised JavaScript origins:
   - your site's address, for example `https://tracker.example.com` (no path or trailing slash)
   - `http://localhost` and `http://localhost:8000` (optional, for testing locally)

   Leave **Authorised redirect URIs** empty.
4. Copy the **Client ID**, which ends in `.apps.googleusercontent.com`, into the Sheet's **Settings**
   tab, cell **B2**. That's the only place it goes; the page gets it from the API.
5. In cell **B3**, replace the dummy emails with the Google account emails that may sign in, separated by
   commas. Dummies never grant access.
6. Both cells are checked as you edit them, and **Track → Check setup** repeats the check. It reports an
   empty cell, a pasted client secret, a leftover dummy or a mistyped email. When all is well, it lists
   who can sign in.

Keep real emails in the Sheet only. If you'd rather put them in the script, replace
the dummies in the `ALLOWED_EMAILS_START` list (one email per line) in the Apps Script editor and run `setup`.
Don't commit that copy to GitHub. `setup` copies the list only while the Sheet has no real email; after that, change B3.

**"The tracker isn't set up yet"** at the `/exec` URL means a tab is missing or `setup` stopped partway. Run
**Track → Set up / repair tabs**, then **Check setup**. If the Settings tab was made by hand, `setup` renames it
to "Settings (old)" and carries its client ID and emails over to a new one.

**Don't use the client secret.** This is a client-side sign-in: Google gives the page a signed ID
token, and `Code.gs` has Google confirm it, then checks that it was issued for this client ID and that
the email is in `ALLOWED_EMAILS`. Nothing needs the secret, so don't paste it into the Sheet, the script
or the page.

### 3. Deploy the API
1. In Apps Script: **Deploy → New deployment → Web app.** Set *Execute as*: **Me** and *Who has access*: **Anyone**.
2. Copy the Web app URL (it ends in `/exec`) into `index.html`: `const API_URL = "…/exec";`
   It's the only value to set in that file.

"Anyone" lets the page reach the API. It doesn't open up your data: without a valid Google sign-in
from an allowed email, the API returns only the client ID for Google's button, this
month's office days against the target and the working days left. Keep the Sheet itself unshared.

If you change `Code.gs` later, use **Deploy → Manage deployments → Edit → New version**. That keeps the same URL.

### 4. Host the page
Any static host works. You only need to serve `index.html`, `logic.js` and `robots.txt`. With GitHub Pages:

1. Push this folder to a GitHub repo and turn on Pages under **Settings → Pages**.
2. For your own domain, add a **CNAME** record at your DNS provider pointing to
   `<your-github-username>.github.io`, then enter the domain under **Custom domain**.
3. Once DNS resolves, tick **Enforce HTTPS**.

With **Deploy from a branch**, GitHub commits your domain to the repo in a `CNAME` file. With **GitHub
Actions** as the source, it doesn't.

### 5. Optional
- In the Sheet, use **Track → Install 1st-of-month trigger**. It creates each new month's tab at about
  00:05 IST on the 1st, even if you don't open the page that day. Without it, the tab is created the
  first time you sign in that month.

## Crawlers

`robots.txt` disallows all bots, and the page also has a `noindex` tag. Crawlers read `robots.txt` only from the
root of a domain, so it works on a custom domain but not under `username.github.io/repo/`. Both are requests that
well-behaved bots follow. What protects your records is that the API doesn't send them without a sign-in.

## Trying it without the Sheet

Open the page with `API_URL` empty, or with `?mock` added to the address. Demo mode keeps sample
data in your browser. Add `?mock&today=2027-01-02` to see what a month change looks like.

```
python3 -m http.server 8000   # then open http://localhost:8000/?mock
```

## Day to day

- **On your phone:** open your site, sign in with Google once, and add it to your Home Screen.
  Google sign-ins last an hour. The page usually renews yours by itself; if it can't, it asks you to
  sign in again.
- **On two devices:** the page reloads the latest data when you come back to it after a minute or more.
- **A forgotten day this month:** tap it on the calendar.
- **A forgotten day last month:** it can't be added, because past months are frozen. That's by design.
