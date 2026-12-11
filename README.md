# Money

Home-screen version of the Money tracker. Entries still go into your Money Google Sheet,
in the same year sheets and Entry Log as before. The app opens without the Google banner,
and entries made with no internet wait on the phone until you are back online.

Your sheet's own script (Dashboard panels, the "Money" menu) stays as it is.

## 1. Make the Money Sync script (once)

1. Go to script.google.com → **New project**. Name it **Money Sync**.
2. Replace everything in Code.gs with the contents of `MoneySync.gs`.
3. Open your Money sheet. Copy the long ID from its link (the part between `/d/` and `/edit`)
   and paste it into `SHEET_ID` near the top of the script. Save.
4. Pick **setup** in the function list → **Run** → allow access.
   The Execution log shows your **private key**. Copy it somewhere safe.
5. **Deploy → New deployment → Web app**. Execute as: **Me**. Who has access: **Anyone**.
   Copy the Web app URL (it ends in `/exec`).

"Anyone" is needed because the app runs outside Google. Without the key the script answers
nothing and changes nothing. If the key ever leaks, run **newKey** and enter the new one in the app.

## 2. Put the app on GitHub Pages

1. On github.com → **New repository** → name it `money` → Public → Create.
2. **Add file → Upload files** → drop in everything from this folder
   (index.html, sw.js, manifest.webmanifest, the three icon PNGs; README is optional).
   Do **not** upload MoneySync.gs with a key in it. It holds no key by itself, but keep your key out of the repository.
3. **Settings → Pages** → Source: *Deploy from a branch* → Branch: `main`, folder `/ (root)` → Save.
4. After a minute the app is at `https://methun1.github.io/money/`.

## 3. On the iPhone

1. Open that address in **Safari** → Share → **Add to Home Screen**.
2. Open Money from the home screen → paste the Sync address and private key → **Connect**.

The ⚙︎ button next to the month picker opens these settings again.

## Updating later

Change a file in the repository and commit. The app picks up the new version the next time it opens with internet.
If you change the Money Sync script, use **Deploy → Manage deployments → Edit → New version** so the address stays the same.
