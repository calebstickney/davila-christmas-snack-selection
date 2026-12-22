# Davila Christmas Snack Selection

A family page for Christmas snacks. It opens by asking your name. New people choose at least 3 favorite snacks (up to 8), by picking ones already on the list from a drop-down or typing their own; people already on the list go straight to everyone's favorites and sign up to buy one or more. A snack more than one person asked for can have one buyer for each of them. If a name is close to one already there (John and John Smith), the page offers the existing names to choose from.

The page is hosted on GitHub Pages. The list is kept in a Google Sheet, through a small Google Apps Script (`Code.gs`).

## Connect the Google Sheet

1. Create a new sheet at https://sheets.new and name it.
2. Choose **Extensions > Apps Script**. Replace everything in the editor with the contents of `Code.gs`, then save.
3. Choose **Deploy > New deployment**, click the gear, and pick **Web app**.
4. Set **Execute as** to **Me** and **Who has access** to **Anyone**. Click **Deploy** and approve access to your sheet.
5. Copy the web app URL, which ends in `/exec`.
6. Paste it between the quotes in `config.js`, then commit and push.

If you change `Code.gs` later, use **Deploy > Manage deployments > Edit > New version** so the URL stays the same.

## Good to know

- There is no sign-in. Anyone with the link can add, change or remove entries, so stick to first names.
- You can fix entries directly in the sheet's `People` and `Cooks` tabs.
- The leaderboard shows how many of each person's favorites someone is buying, fewest first.
- The page checks for changes every 15 seconds, or once a minute when nobody has touched it for 5 minutes.
