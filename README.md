# MABLS Pro-Forma

An interactive financial pro-forma model for MABLS, built with **React + Vite**. It models revenue, net income, and cash balance across multiple lender/brokerage product lines, with live charts, editable deal timing, and one-click export to Excel and PDF.

> **Good news for setup:** this app is **100% frontend**. There is **no backend, no database, and no API keys to configure**. Everything runs in the browser, and your edits are saved automatically to the browser's `localStorage`.

---

## 1. Prerequisites

You need **Node.js 18 or newer** installed. Check what you have:

```bash
node -v
```

If it prints something like `v18.x` or higher, you're good. If not, install the LTS version from [nodejs.org](https://nodejs.org).

---

## 2. Install

From inside this project folder, run this once:

```bash
npm install
```

This downloads everything the app needs (React, charts, the Excel library, icons). It creates a `node_modules` folder — you never edit that, and it's already excluded from git.

> You may see an npm warning about "vulnerabilities" coming from the `xlsx` package. That's expected and safe for local/internal use — it does not affect how the app runs.

---

## 3. Run it (development)

```bash
npm run dev
```

This starts a local server and **opens the app in your browser automatically** at:

```
http://localhost:5173
```

Leave this running while you work. Any change you save to the code refreshes the page instantly (hot reload).

To stop the server, press `Ctrl + C` in the terminal.

---

## 4. Build for production / deploy

When you want a shippable version:

```bash
npm run build
```

This creates a `dist/` folder containing static files (HTML, JS, CSS). To preview that production build locally:

```bash
npm run preview
```

### Deploying

Because it's static, you can drag-and-drop the `dist/` folder onto any static host:

- **Vercel** — run `npx vercel` in the project folder, or connect the git repo. Zero config.
- **Netlify** — drag the `dist/` folder onto the Netlify dashboard, or connect the repo with build command `npm run build` and publish directory `dist`.
- **GitHub Pages / Cloudflare Pages / S3** — upload the contents of `dist/`.

No environment variables or server setup needed.

---

## 5. One thing to know about exports

The **Excel** and **PDF** export buttons, plus the custom fonts, load a few libraries from a public CDN the first time you use them (ExcelJS, jsPDF, Google Fonts). That means:

- The app itself works fully offline.
- The **export buttons and webfonts need an internet connection** the first time they run.

If you ever need exports to work fully offline, tell me and I'll show you how to bundle those libraries locally instead of loading them from the CDN.

---

## 6. Where the data lives

All the model's starting numbers (customers, deal timing, expenses, funding assumptions) live in one place: the `DATA` object near the **top of `src/MablsProforma.jsx`** (around line 18).

- Editing those values changes the model's defaults.
- When you adjust things in the running app (toggles, deal months, etc.), those changes are saved to your browser automatically and reload next time. Use the **Reset** button in the app to clear them and return to the defaults baked into `DATA`.

---

## 7. Project structure

```
mabls-proforma/
├── index.html               # Page shell — React mounts here
├── package.json             # Dependencies + npm scripts
├── vite.config.js           # Build/dev-server config
├── .gitignore
├── MABLS_Deal_ROI_AllDeals.pdf   # Source ROI reference doc (not used by the app)
└── src/
    ├── main.jsx             # Entry point — renders the component
    ├── index.css            # Minimal global reset
    └── MablsProforma.jsx    # The entire app (model, charts, exports, UI)
```

The whole application is one component, `MablsProforma.jsx`. If you want it split into smaller files for easier editing, just ask.

---

## Quick reference

| Command           | What it does                                  |
| ----------------- | --------------------------------------------- |
| `npm install`     | Install dependencies (run once)               |
| `npm run dev`     | Start dev server at `localhost:5173`          |
| `npm run build`   | Create production files in `dist/`            |
| `npm run preview` | Preview the production build locally          |
