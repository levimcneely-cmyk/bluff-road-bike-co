# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

The marketing site and back-office for Bluff Road Bike Co, a bike repair shop. It is a static site served on GitHub Pages from the repo root. The custom domain is `bluffroadbikeco.com`, set in `CNAME`, and canonical URLs use `https://www.bluffroadbikeco.com/`. There is no build step, package manager, linter, or test suite.

- Preview locally: `python3 -m http.server` from the repo root, then open http://localhost:8000.
- Deploy: push to `main`. GitHub Pages serves it as-is.

## Pages

| File | Purpose | Styling |
|---|---|---|
| `index.html` | Homepage. The contact form posts to Formspree. | `style.css` |
| `about.html` | Story and live charts (Chart.js 4.4.1 from cdnjs). | `style.css` |
| `waiver.html` | E-signature service waiver (`noindex`). | `style.css` plus page `<style>` |
| `admin/index.html` | Password-locked shop admin PWA (`noindex, nofollow`, own manifest and icons). | self-contained inline `<style>` |
| `bluff-supply-tracker.html` | Standalone supply-order tracker with its **own** Apps Script backend and URL/secret hardcoded at the top of its script. That backend's code is not in this repo. | self-contained |

`style.css` is shared by the public pages. Brand tokens (navy, gold, crimson, concrete, manila) and fonts (Bebas Neue, Barlow Condensed, Barlow) are CSS variables at the top. The design motif is a "service rack" of manila repair tags.

Every page carries the Herd Co footer (bison icon plus "© 2026 Herd Co Indy LLC · Greenwood / Indianapolis, Indiana"). On the public pages it is one long inline-styled `<a class="herdco-footer">` with a base64 mask image. Copy it as-is when adding a page. The public pages also load GA4 (`G-XMMHBSPBHL`). New indexable pages need adding to `sitemap.xml`.

## Logo assets

All logo files come from the Bluff Road Bike Co logo kit (vector, traced from the original logo). Colors: navy #021328, gold #E9BD37, crimson #A70D37.

- `mark.svg` / `mark.png`: bison with the star ring, gold and crimson, transparent (home hero, About page).
- `bison.svg` / `bison.png`: gold bison only (nav and footer brand).
- `logo-light.svg`: full stacked logo in navy and crimson for light backgrounds (admin login).
- `logo.png`: full stacked logo on navy (structured-data logo).
- `og-image.png`: 1200x630 link-preview image.
- `bison-circle.png`: gold bison in a navy circle (chart centers, waiver letterhead, admin header).
- `favicon.ico`, `favicon.svg`, `favicon.png`, `apple-touch-icon.png`, `admin/icon-*.png`: browser and home-screen icons.

## Backend architecture

`config.js` sets `window.BRBC.api`, the one Apps Script `/exec` URL shared by `waiver.html`, `admin/index.html` (loaded as `../config.js`), and `about.html`.

That URL is a single Apps Script project bound to the private **BRBC Waiver** Google Sheet (levi@herdcoindy.com). Its two files are in `apps-script/`, and both are pasted into the same project:

- `waiver-backend.gs` owns `doGet`/`doPost`. `doPost` routes on the JSON body. A payload with an `action` field goes to `adminRoute_` (in `admin-backend.gs`). Anything else is a waiver signature: it adds a row to the **Waivers** tab, saves a signed PDF to Drive, and sends emails. `doGet` returns `publicStats_()` (brand and style counts only, no personal info) for the About page charts.
- `admin-backend.gs` handles login (salted hash, HMAC tokens, lockout after 10 failures), bike CRUD on the Waivers tab (one row = one bike, keyed by `Ref ID`), and the **Monthly** profit/loss tab. Functions are prefixed `adm` and globals `ADM_`. Brand grouping lives in `ADM_BRAND_ALIASES`.
- Both files share a global scope (`SHEET_TAB`, `H` header map, `json_`). Columns are matched **by header name**, not position, so don't rename Sheet headers without updating `H`.
- POSTs from the browser use `Content-Type: text/plain` to avoid a CORS preflight. Keep it that way.

`about.html` has two other data sources: a published-to-web Google Sheet CSV for races and athletes, and a fallback legacy stats script URL used if `window.BRBC.api` is unset.

There is no clasp setup. Backend changes are pasted into the Apps Script editor by hand, then deployed as a **new version of the existing deployment** so the `/exec` URL in `config.js` doesn't change. Full setup steps are in `apps-script/README.md`.
