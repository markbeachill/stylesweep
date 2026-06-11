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
https://markbeachill.github.io/stylesweep/addin/taskpane.html
```

## Setup (one-time)

Enable GitHub Pages: repo **Settings → Pages → Deploy from a branch →
`main` / `docs`**. The manifest already points at this repository's
Pages URL, so no edits are needed.

## Install the add-in

Full step-by-step instructions — Word on the web, Word for Windows
(trusted-catalog setup), Word for Mac, organisation-wide deployment,
removing previous versions, and troubleshooting — live on the website:

**https://markbeachill.github.io/stylesweep/addin-install.html**
(source: [`docs/addin-install.html`](../../docs/addin-install.html))

The short version for Word on the web: **Home → Add-ins → More Add-ins →
My Add-ins → Upload My Add-in** → choose `manifest.xml`.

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
