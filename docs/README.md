# docs/ — the GitHub Pages site

This folder is the public website for StyleSweep **and** the host for the
Office task-pane add-in.

## Publish it

1. Push this repository to GitHub.
2. **Settings → Pages → Build and deployment → Source: Deploy from a branch**.
3. Branch: `main`, folder: `/docs`. Save.
4. Your site goes live at `https://markbeachill.github.io/stylesweep/`.

## URLs

All URLs throughout the project are already set for this repository:
site at `https://markbeachill.github.io/stylesweep/`, source at
`https://github.com/markbeachill/stylesweep`. If the repository is ever
renamed or moved, search the project for `markbeachill` and update —
and note that moving it breaks the manifest URL inside every
already-sideloaded copy of the task-pane add-in.

## Where downloads come from

The site's download buttons point at
`https://github.com/markbeachill/stylesweep/releases/latest/download/<file>`
— stable URLs that always serve the newest published release, so the site
never needs editing when you ship a new version. See `../RELEASING.md`
for the (short) release checklist and the exact asset names.

## Contents

- `index.html` — the main page: demo, the two functions, downloads,
  install instructions, uses, FAQ.
- `addin-install.html` — the detailed task-pane add-in installation guide
  (web, Windows, Mac, org deployment, removal, troubleshooting).
- `addin/` — the task-pane web app (`taskpane.html/css/js`) and icons.
  Note: this is loaded **live** by Word, so whatever is on `main` is what
  add-in users get immediately.
- `.nojekyll` — tells GitHub Pages to serve files as-is.
