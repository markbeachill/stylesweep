# Packaging StyleSweep as a Word global add-in (.dotm)

A `.dotm` global template makes the macros available in **every** document,
with optional buttons on the ribbon or Quick Access Toolbar. This is the
classic "Word plugin" route and is the recommended way to use StyleSweep on
desktop Word.

A `.dotm` can't be shipped in a source repository in a reviewable way (the
VBA lives in a binary blob inside the file), so you build it once from
`src/StyleSweep.bas` — it takes about two minutes.

## Build the .dotm

1. Open Word with a blank document.
2. Press **Alt+F11** to open the VBA editor.
3. In the Project pane, select **Project (Document1)** — *not* Normal.
4. **File → Import File…** and choose `src/StyleSweep.bas`.
5. Back in Word: **File → Save As**, choose file type
   **Word Macro-Enabled Template (*.dotm)**, and name it `StyleSweep.dotm`.

## Install it as a global add-in

Copy `StyleSweep.dotm` into Word's STARTUP folder, then restart Word:

- **Windows:** `%APPDATA%\Microsoft\Word\STARTUP`
  (paste that into File Explorer's address bar)
- **Mac:** `~/Library/Group Containers/UBF8T346G9.Office/User Content/Startup/Word`

Anything in STARTUP loads automatically every time Word starts. You can
verify under **File → Options → Add-ins → Manage: Word Add-ins**.

## Add buttons (optional but nice)

**Quick Access Toolbar (fastest):**
1. **File → Options → Quick Access Toolbar**.
2. "Choose commands from" → **Macros**.
3. Add `CleanText` and `CleanTextAndTables`, then use **Modify…** to give
   each a friendly icon and name.

**Ribbon:**
1. **File → Options → Customize Ribbon**.
2. Create a **New Group** on the Home tab (rename it "StyleSweep").
3. "Choose commands from" → **Macros**, add both macros to the group.

## Security note

Word may warn about macros the first time. The macro is plain text in this
repository (`src/StyleSweep.bas`) — read it before you build, that's the
point of shipping source. If your organisation requires signed macros, sign
the `.dotm` with a code-signing certificate via **Tools → Digital Signature**
in the VBA editor.

## Just want it in your own copy of Word, no file to install?

Import `src/StyleSweep.bas` directly into the **Normal** project in the VBA
editor instead. Same result for a single machine; the `.dotm` route is
better for sharing with colleagues.
