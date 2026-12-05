# Pitman Pizza Stock Take

A phone-friendly website staff use each day to count stock at Bedlington, Morpeth and Bunker.
Counts save straight into the "Pitman Pizza Stock Take" Google Sheet, and the **Order list** tab
reads the sheet's Combined Stock tab to show what needs ordering.

## How it fits together

- `index.html`: the website (hosted free on GitHub Pages).
- `config.js`: holds the address of the Google Apps Script that talks to the sheet.
- `apps-script/Code.gs`: the script that lives inside the Google Sheet. It checks the access code in `config.js` against the Settings tab,
  writes each count into the **In stock** column, and records who changed what in a **Count Log** tab.

Until `config.js` has a script address, the site runs in demo mode with sample data and saves nothing.

## Connecting it to the sheet (one-time)

1. Open the Google Sheet → **Extensions → Apps Script**.
2. Delete what's there, paste in everything from `apps-script/Code.gs`, and save.
   The access code ("Shop PIN") and the list of sites live in the sheet's **Settings** tab, so they can be
   changed there at any time without redeploying.
3. **Deploy → New deployment** → type **Web app**. Set *Execute as:* **Me**, *Who has access:* **Anyone**.
   Click **Deploy** and allow access when Google asks.
4. Copy the **Web app URL** (ends in `/exec`) and paste it into `config.js` between the quotes.

If you edit `Code.gs` later, use **Deploy → Manage deployments → Edit → New version** so the URL stays the same.

## Daily use

1. Open the site and enter your name (no PIN needed).
2. Pick your site, count each section (tap − / + or type a number). Leave an item blank if you
   haven't counted it; enter 0 if there's none.
3. Tap **Save counts**. Items below par show in red.
4. **Order list** shows the combined order once every site has counted.
5. To start a fresh count, use **Start a new count** at the bottom of a site's page.
