# On My List

A personal TV tracker that works on desktop and phone.

- **Streaming**: a card deck of what you're watching now. Swipe, or use the arrows, to browse.
- **Show page**: tap any poster and it opens full screen. The Watchlist / Up Next / Streaming / Finished buttons show where the show is and move it. Each season has 10 stars: filled with your rating once finished, empty while streaming. Tap a star on the season you're streaming to rate it and mark it finished.
- **This time last year**: under Up Next, shows you finished a season of around the same time last year (last month, this month or next month, one year back) whose next season is out now. Add one to Up Next with one tap, or hide it.
- **Only confirmed seasons in Up Next**: a show sits in Up Next only while its next season is out, dated or announced. If no new season is announced, it waits under *Waiting for news* and comes back to Up Next by itself once one is. Ended shows with nothing left to watch move to Finished.
- **Up Next / New seasons out / Coming back / Waiting for news / Remind me later**: rows on Home, sorted by live status from [TVmaze](https://www.tvmaze.com). Every show links to its IMDb page.
- **Watchlist**: import your IMDb watchlist export (.csv). TV series and mini-series are added.
- **More like this**: recommendations and wide artwork from TMDB, after you add a free TMDB key in Settings.
- **History**: every season you've finished, with ratings and seasons per year.
- **Recent**: month calendars with the show poster on each day you finished a season, and the same month a year earlier beside it (big year titles, tap a poster to open the show, several shows on one day show +N). *Last 10 / Last 20* switch to the plain list. Past days, today and days still to come are tinted differently. Year buttons (Latest, 2026, 2025, …) browse any year's months. On posters from an earlier year, hover (or tap on a phone) to add the next season to Up Next.
- **Slide rows**: with a mouse, press and slide any row of posters to scroll it. In Up Next, hold for a moment and then drag to reorder.
- **Wide background**: on a computer, the show page uses the show's landscape artwork as its background (from TMDB if you added a key, otherwise from Cinemeta), with the text kept legible. It falls back to the poster if none is available.
- **Your rating on posters**: shows you've rated carry a small "7 ★" (the average of your season ratings) on their poster.
- **IMDb ratings**: shown next to yours (yours is cyan, IMDb's is yellow), with nothing to set up (from Cinemeta, refreshed weekly). For IMDb's own data through OMDb instead, add a free [OMDb](https://www.omdbapi.com/apikey.aspx) key in Settings.
- **Already watched**: on a show's page, tap **Mark watched** on a season to count it and everything before it as watched, without a date or rating. Up Next and reminders always point at the season after the last one you watched, so logging Fargo S05 moves an old "Fargo S04" to S06. Stepping the season by hand with − / + keeps it where you put it (for a rewatch).

- **Accounts**: sign up with email and password, or with Google. Your list syncs live between your phone and computer, and friends can make their own accounts with their own private lists.

It is a static site with no build step, hosted on GitHub Pages. Accounts and sync use [Firebase](https://firebase.google.com) (free plan). Your viewing history is never in this repository.

## Set up (once)

1. **Turn on GitHub Pages**: repository → Settings → Pages → Source: *Deploy from a branch* → Branch: `main` / root → Save. The app is live at https://alibahrainbus-boop.github.io/Kino/.
2. **Create the Firebase project** at [console.firebase.google.com](https://console.firebase.google.com) → *Create a project* (any name, e.g. Kino; Google Analytics is not needed).
3. **Turn on sign-in**: *Build → Authentication → Get started*. Under *Sign-in method*, enable **Email/Password**, then **Google** (pick your email as the support email). Under *Settings → Authorized domains*, add `alibahrainbus-boop.github.io`.
4. **Create the database**: *Build → Firestore Database → Create database*. Pick the location closest to you and start in **production mode**. Then open the **Rules** tab, replace everything with the contents of [`firestore.rules`](firestore.rules), and choose **Publish**. These rules let each person read and write only their own list.
5. **Connect the app**: *Project settings* (gear icon) → *Your apps* → the web icon `</>` → register an app (no Firebase Hosting). Copy `apiKey`, `authDomain`, `projectId` and `appId` into [`config.js`](config.js). These values are meant to be public; the rules in step 4 are what protect the data.
6. **Sign up** in the app on your computer. The list already on that device moves into your account. Then sign in on your phone with the same email, and add it to your home screen: Share → *Add to Home Screen* on iPhone, or ⋮ → *Install app* on Android.

Until `config.js` is filled in, the app works without accounts: the list stays on the device, with optional sync through a secret GitHub Gist in Settings.

Optional: put a TMDB key in `sharedTmdbKey` (or an OMDb key in `sharedOmdbKey`) in `config.js` so everyone gets "More like this" (or IMDb ratings) without adding their own key.

## Importing your IMDb watchlist

On IMDb, open Your Watchlist, then the ⋯ menu → **Export**, and choose the downloaded .csv in the app's **Watchlist** tab. Shows are matched exactly by their IMDb ID. Movies are skipped. Import again whenever your IMDb watchlist changes; only new titles are added.

## Importing from Excel

Only the sheets named like `TV '19_to_'21` are read. *Films*, *TV* and *Summer Schedule* are ignored.

- Columns B–G (show, season, renewed, channel, finish date, rating) become your history.
- On the newest sheet, the **Now** column (J/K) becomes Streaming. Columns L, M, N and the *Short series* column (Q/R) become Up Next.
- If a Now/Next entry is a season you already logged as finished, or an older one than your latest (Fargo S04 when S05 is logged), it moves on to the season after your latest (for example Curb Your Enthusiasm S08 becomes S09). Ended shows are skipped.

Importing again later only adds rows that are missing. Anything you changed in the app is kept.

## Files

`index.html`, `style.css`, `app.js` (the app), `cloud.js` (accounts and sync), `config.js` (Firebase settings), `firestore.rules` (database security rules), `vendor/firebase.js` (the Firebase library, bundled), `xlsx-import.js` (reads the workbook in the browser), `manifest.webmanifest` and icons (for installing on a phone).
