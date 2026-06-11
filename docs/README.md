# docs/ — the GitHub Pages site

This folder is the public website for StyleSweep **and** the host for the
Office task-pane add-in.

## Publish it

1. Push this repository to GitHub.
2. **Settings → Pages → Build and deployment → Source: Deploy from a branch**.
3. Branch: `main`, folder: `/docs`. Save.
4. Your site goes live at `https://YOUR-USERNAME.github.io/stylesweep/`.

## After publishing — three small edits

Replace `YOUR-USERNAME` with your GitHub username in:

- `addin/office-js/manifest.xml` (all URLs)
- `docs/downloads/manifest.xml` (same file, the downloadable copy)
- `docs/index.html` (the two GitHub links)

## Contents

- `index.html` — the one-page site: demo, the two functions, downloads,
  install instructions, uses, FAQ.
- `addin/` — the task-pane web app (`taskpane.html/css/js`) and icons.
- `downloads/` — direct-download copies of `StyleSweep.bas` and
  `manifest.xml`. If you change the originals in `src/` or
  `addin/office-js/`, copy them here again.
- `.nojekyll` — tells GitHub Pages to serve files as-is.
