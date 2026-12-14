# On My List

A personal TV tracker that works on desktop and phone.

- **Streaming**: a card deck of what you're watching now. Swipe, or use the arrows, to browse.
- **Show page**: tap any poster and it opens full screen. The Watchlist / Up Next / Streaming / Finished buttons show where the show is and move it. Each season has 10 stars: filled with your rating once finished, empty while streaming. Tap a star on the season you're streaming to rate it and mark it finished.
- **Up Next / New seasons out / Coming back / Waiting for news / Remind me later**: rows on Home, sorted by live status from [TVmaze](https://www.tvmaze.com). Every show links to its IMDb page.
- **Watchlist**: import your IMDb watchlist export (.csv). TV series and mini-series are added.
- **More like this**: recommendations and wide artwork from TMDB, after you add a free TMDB key in Settings.
- **History**: every season you've finished, with ratings and seasons per year.

It is a static site with no build step and no server. Your data stays in your browser and in a **secret GitHub Gist** that syncs your devices. Your viewing history is never in this repository.

## Set up (once)

1. **Turn on GitHub Pages**: repository → Settings → Pages → Source: *Deploy from a branch* → Branch: `main` / root → Save. After a minute the app is live at `https://<your-username>.github.io/<repository-name>/` (for this repository: https://alibahrainbus-boop.github.io/Kino/).
2. **Create a sync token**: github.com → Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token. Under *Account permissions*, set **Gists** to *Read and write*. Nothing else is needed. Copy the token.
3. **On your computer**, open the app, choose **Import my Excel list**, and select `On_My_List.xlsx`. Then open **Settings** (the round button at the top right), paste the token, and choose **Connect sync**. This creates the secret gist.
4. **On your phone**, open the same address, paste the same token under *Already set up on another device?*, and your list loads. Then add it to your home screen: Share → *Add to Home Screen* on iPhone, or ⋮ → *Install app* on Android.

## Importing your IMDb watchlist

On IMDb, open Your Watchlist, then the ⋯ menu → **Export**, and choose the downloaded .csv in the app's **Watchlist** tab. Shows are matched exactly by their IMDb ID. Movies are skipped. Import again whenever your IMDb watchlist changes; only new titles are added.

## Importing from Excel

Only the sheets named like `TV '19_to_'21` are read. *Films*, *TV* and *Summer Schedule* are ignored.

- Columns B–G (show, season, renewed, channel, finish date, rating) become your history.
- On the newest sheet, the **Now** column (J/K) becomes Streaming. Columns L, M, N and the *Short series* column (Q/R) become Up Next.
- If a Now/Next entry is a season you already logged as finished, it moves on to the following season (for example Curb Your Enthusiasm S08 becomes S09). Ended shows are skipped.

Importing again later only adds rows that are missing. Anything you changed in the app is kept.

## Files

`index.html`, `style.css`, `app.js` (the app), `xlsx-import.js` (reads the workbook in the browser), `manifest.webmanifest` and icons (for installing on a phone).
