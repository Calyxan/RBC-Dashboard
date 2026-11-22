# RBC League

A home-screen web app that reads your Retro Bowl College schedule and ranking screenshots and keeps every game for every team.

## Put it online (one time)
1. On github.com, create a new **public** repository, for example `rbc-league`.
2. Choose **Add file → Upload files**, and drag in every file from this zip (not the folder itself). Add your **uniforms.xlsx** too. Commit.
3. Open **Settings → Pages**. Under "Build and deployment", set Source to **Deploy from a branch**, Branch to **main** and the folder to **/ (root)**. Save.
4. After a minute the site is live at `https://YOUR-NAME.github.io/rbc-league/`.
5. On your iPhone, open that link in **Safari**, tap **Share → Add to Home Screen**.

## Each week
1. Tap **+ Import week**.
2. Select every Schedule page for that week (or every Postseason / Season End page) **plus the 3 Ranking pages**.
3. Check the review screen. Anything flagged is listed first and can be edited. Tap **Save week**.

Import one week at a time. Re-importing a week replaces it. A mistaken week can be deleted under **Data**.

## Updating teams
Replace `uniforms.xlsx` in the repository with a new version (same name). The app reloads it every time it opens. It matches teams by code first, then by name, so a recolor, a rename or a new code all keep that team's history.
If a team changes its name **and** its code at once, open **Data** and link the old entry to the new team.

## Your data
Games are stored in the browser on your phone, not on GitHub. Use **Data → Export backup** now and then, and always before deleting the home-screen app.

## Updating the app files
If you ever upload new versions of the app files, also change `VERSION` at the top of `sw.js` so phones pick up the update.
