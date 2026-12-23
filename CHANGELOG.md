# Changelog

All notable changes to this project are documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased]

### Fixed
- Nested lists keep their levels; sub-items were flattened to level 1.
- Separate numbered lists keep their own numbering instead of running on
  from the list before. (Lists whose numbering is tied to a paragraph style,
  such as List Number, can still run on.)
- `CleanTextAndTables` keeps bullets and numbering inside table cells.
- `CleanTextAndTables` works on tables with vertically merged cells; it used
  to stop with an error and leave the rest of the document unfinished.
- Bold and italic on part of a word survive, and no longer spread to the
  following space.
- If a macro stops with an error, bold, italic and lists are still restored.
- Table borders no longer depend on the English style name "Table Grid".
- Task pane: partly bold or italic words survive, table borders use the
  location names Word documents, and tables that could not be fully tidied
  are reported instead of being skipped silently.
- `install.ps1`: a failed download no longer removes the installed copy.

## [1.0.0] - 2026-06-11

### Added
- Renamed project to **StyleSweep** (formerly `reapply-normal`).
- Clear public macro names: `CleanText` and `CleanTextAndTables`
  (old names `ReapplyNormal` / `ApplyFormatting` kept as aliases).
- `Option Explicit` and full variable declarations throughout.
- Single shared style-name constants (`StyleSweep Table`, `StyleSweep Table Text`)
  replacing the inconsistent `TableStyle102`/`TableStyle103` names.
- `Application.ScreenUpdating` toggled off during runs for speed.
- Basic error handling so a failure mid-run still closes the undo record
  and restores screen updating.
- Locale-safe lookup of the Normal style via `wdStyleNormal`.
- Office JS task-pane add-in (`addin/office-js` + `docs/addin`) for
  Word on the web and macro-restricted environments.
- GitHub Pages documentation site (`docs/`), including a dedicated
  add-in installation guide (`addin-install.html`) covering Word on the
  web, Windows trusted-catalog setup, Mac, organisation-wide deployment,
  removal of previous versions, and troubleshooting.
- Windows installer (`installer/StyleSweep.iss`, Inno Setup): per-user
  install of `StyleSweep.dotm` into Word's STARTUP folder, replacing any
  existing StyleSweep template; uninstall via Settings -> Apps.
- PowerShell alternative `installer/install.ps1` (supports `-Uninstall`).
- Release workflow: built artifacts ship as GitHub Release assets; the
  website downloads use stable `releases/latest/download/` URLs. See
  `RELEASING.md`.
- Repository housekeeping: README, LICENSE (Unlicense), CONTRIBUTING,
  issue templates, .gitignore, .gitattributes.

### Fixed
- Bold **and** italic words are now recorded correctly ("X" code); in the
  original, the combined case could never trigger and such words lost
  their italics.

## [Original] - 2024

- `reapply-normal` macro by Mark Beachill, public domain:
  `ReapplyNormal` and `ApplyFormatting` for cleaning ChatGPT/Markdown
  text pasted into Word.
