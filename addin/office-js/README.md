# StyleSweep — Word task-pane add-in (Office JS)

A modern Word add-in with two buttons mirroring the VBA macros:

- **Clean text** — reapply the Normal style to body paragraphs, preserving
  word-level bold/italic.
- **Clean text + tables** — the above, plus compact formatting for every
  table (8 pt text, light-grey borders, grey header row, tight padding).

It runs on Word for Windows, Word for Mac, and **Word on the web** — useful
where VBA macros are blocked by policy.

## How it's hosted

Office add-ins are web apps. The task pane (HTML/CSS/JS) lives in this
repository at [`docs/addin/`](../../docs/addin/), so once you enable GitHub
Pages for the `docs/` folder, GitHub hosts the add-in for free at:

```
https://YOUR-USERNAME.github.io/stylesweep/addin/taskpane.html
```

## Setup (one-time)

1. Enable GitHub Pages: repo **Settings → Pages → Deploy from a branch →
   `main` / `docs`**.
2. Edit `manifest.xml` in this folder and replace every `YOUR-USERNAME`
   with your GitHub username.

## Sideload the add-in

**Word on the web (easiest):**
1. Open a document at office.com.
2. **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**.
3. Choose `manifest.xml`. A *StyleSweep* button appears on the Home tab.

**Word for Windows:** share the manifest from a network folder via
**File → Options → Trust Center → Trusted Add-in Catalogs**, then insert it
from **My Add-ins → Shared Folder**. (See Microsoft's docs: "Sideload an
Office Add-in for testing".)

**Word for Mac:** copy `manifest.xml` to
`~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` and restart
Word; it appears under **My Add-ins**.

## Honest limitations vs. the VBA macro

The Word JavaScript API is more restricted than VBA, so the add-in is a
close approximation rather than an identical port:

- **List preservation** relies on Word's own behaviour when a paragraph
  style is reapplied; the API cannot capture and reapply a list template the
  way VBA can. In practice bullets and numbering survive in most documents,
  but edge cases exist.
- **Table formatting** is applied as direct formatting rather than by
  creating named, reusable styles (style creation needs a newer API set
  than many installations have).
- **Speed:** word-by-word formatting capture is slower over the JS API;
  very large documents are better served by the VBA macro.

For full fidelity on desktop Word, use the macro in
[`src/StyleSweep.bas`](../../src/StyleSweep.bas) or the `.dotm` add-in
(see [`addin/vba-template`](../vba-template/README.md)).
