# Artwork & Mock-up Sample Tracking System — frontend-only (standalone)

A no-backend version you can put online for free, entirely on GitHub. Data is
saved **in each browser** (not shared between people or devices). Good for trying
it out or single-person use; add the backend later for shared, central data.

## What "frontend-only" means

- ✅ Works fully in the browser — login, board, check-out/return, obsolete,
  Excel import/export, everything.
- ✅ Data survives refresh (saved in that browser).
- ⚠️ Data is **per-browser**: two people on two computers won't see each other's
  changes, and clearing browser data clears the app's data.
- Admin password is `admin123` (this version has no real server, so it's a
  simple gate, not real security — don't use it for sensitive data).

---

## Option A — Put it online with GitHub (all on GitHub, free)

This repo includes a workflow that **builds and publishes it automatically** —
you don't need to build anything on your computer.

1. **Push this folder to a GitHub repo** (GitHub Desktop: New Repository → copy
   these files in → commit → Publish). Any repo name is fine.
2. On GitHub, go to the repo's **Settings → Pages**.
3. Under **Build and deployment → Source**, choose **GitHub Actions**.
4. That's it. Every time you push, GitHub builds the app and publishes it.
   After the first run (watch the **Actions** tab — takes ~1–2 min), your app is
   live at:
   ```
   https://<your-username>.github.io/<your-repo-name>/
   ```

To update the app later, just push changes — it redeploys itself.

---

## Option B — Even simpler, no GitHub: Netlify Drop

If you just want it online in two minutes:

1. On your computer (needs Node.js installed): run `npm install` then
   `npm run build`. This creates a `dist` folder.
2. Go to **app.netlify.com/drop** in your browser.
3. Drag the `dist` folder onto the page.
4. It's live instantly at a Netlify URL. (Free; no account needed to start.)

---

## Run it on your own computer first (optional)

```
npm install
npm run dev
```
Open the printed localhost link.

---

## Moving to the shared version later

When you want central, shared data (everyone sees the same board), switch to the
all-in-one package (`artwork_tracking_app_allinone.zip`) which includes the
backend. Your familiarity with this version carries straight over — it's the
same app, just talking to a server instead of the browser.
