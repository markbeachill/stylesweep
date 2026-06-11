# installer/ — Windows installer for the StyleSweep Word plugin

This folder produces **StyleSweepSetup.exe**, a per-user Windows installer
that puts `StyleSweep.dotm` into Word's STARTUP folder (and removes any
older StyleSweep template first). No admin rights needed.

A script alternative, `install.ps1`, does the same job for people who
prefer not to run an .exe — it also supports `-Uninstall`.

> The installer covers the **VBA plugin** only. The Office JS task-pane
> add-in is not file-based on Windows; it is sideloaded or deployed via
> Microsoft 365 admin — see `addin/office-js/README.md`.

## Step 1 — Build StyleSweep.dotm (once per release)

The `.dotm` is a binary, so it isn't kept in the repository; you build it
from `src/StyleSweep.bas` in about two minutes:

1. Open Word with a blank document.
2. Press **Alt+F11**; in the Project pane select **Project (Document1)** —
   *not* Normal.
3. **File → Import File…** → choose `src/StyleSweep.bas`.
4. Back in Word: **File → Save As** → type **Word Macro-Enabled Template
   (*.dotm)** → save as `StyleSweep.dotm` **into this folder**.
5. Close Word without saving the document itself.

## Step 2 — Compile the installer

1. Install [Inno Setup 6](https://jrsoftware.org/isinfo.php) (free).
2. From this folder run:

   ```
   iscc StyleSweep.iss
   ```

   (or open `StyleSweep.iss` in the Inno Setup GUI and press Compile).
3. The result is `Output\StyleSweepSetup.exe`.

## Step 3 — Publish

Attach **StyleSweepSetup.exe** and **StyleSweep.dotm** to a GitHub release
with exactly those file names — the website's download buttons use the
stable `releases/latest/download/<name>` URLs, which only work if asset
names stay the same between releases. Full checklist: [`../RELEASING.md`](../RELEASING.md).

## What the installer does, exactly

- Asks the user to close Word (templates in STARTUP are locked while
  Word runs).
- Deletes `%APPDATA%\Microsoft\Word\STARTUP\StyleSweep*.dotm`.
- Copies the new `StyleSweep.dotm` there.
- Registers a per-user uninstall entry (Settings → Apps → StyleSweep),
  whose uninstaller removes the template again.

## What it deliberately does not do

It does **not** touch `Normal.dotm`. If someone previously pasted the
macro into Normal by hand, removing it programmatically would require
Word automation plus the "Trust access to the VBA project object model"
security setting — not something an installer should ask for. Manual
removal: Alt+F11 → Normal project → right-click the StyleSweep module →
Remove.

## Unsigned-executable warning

The compiled .exe is unsigned, so Windows SmartScreen may show
"Windows protected your PC" → **More info → Run anyway**. Mention this
next to the download link. If that bothers your users, options are code
signing (paid certificate) or pointing them at `install.ps1` / the manual
copy instead.
