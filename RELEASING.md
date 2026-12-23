# Releasing StyleSweep

Releases are occasional — only when something worth shipping has changed.
The website's download buttons all point at
`https://github.com/markbeachill/stylesweep/releases/latest/download/<file>`,
which always serves the newest release **provided asset names never change**.

## Asset names (must match exactly, every release)

| Asset | Built from / copied from |
|---|---|
| `StyleSweepSetup.exe` | compiled from `installer/StyleSweep.iss` |
| `StyleSweep.dotm` | built in Word from `src/StyleSweep.bas` |
| `StyleSweep.bas` | copy of `src/StyleSweep.bas` from a git checkout (it must have Windows CRLF line endings; GitHub's Raw view gives LF, which the VBA editor can misread) |
| `manifest.xml` | copy of `addin/office-js/manifest.xml` |
| `install.ps1` | copy of `installer/install.ps1` |

## Checklist

1. **Update versions**: `CHANGELOG.md` entry; `AppVersion` in
   `installer/StyleSweep.iss`; `<Version>` in `addin/office-js/manifest.xml`
   if the add-in changed.
2. **Commit and push** to `main`.
3. **Build the .dotm**: import `src/StyleSweep.bas` into a blank document's
   VBA project, save as `StyleSweep.dotm` (see `installer/README.md`).
4. **Compile the installer**: `iscc installer/StyleSweep.iss` →
   `installer/Output/StyleSweepSetup.exe`.
5. **Smoke test**: run the installer on a machine (or fresh user profile),
   start Word, Alt+F8 → run `CleanTextAndTables` on a scratch document with
   bullets, bold/italic words, and a table. Then test uninstall from
   Settings → Apps.
6. **Draft the release** on GitHub: tag `vX.Y.Z`, title `StyleSweep X.Y.Z`,
   paste the changelog entry, attach the five assets above with exactly
   those names.
7. **Publish.** The site's download links update themselves.

## Remember: the task pane releases differently

The Office JS task pane (`docs/addin/`) is loaded live from GitHub Pages —
whatever is on `main` is what every user gets immediately. Don't merge
experimental task-pane changes to `main` unless they're ready to ship.
