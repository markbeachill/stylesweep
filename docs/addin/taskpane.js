/* StyleSweep task-pane add-in
 *
 * Mirrors the two VBA macros as closely as the Word JavaScript API allows:
 *   cleanText()          ~ CleanText      (reapply Normal, keep bold/italic)
 *   cleanTextAndTables() ~ CleanTextAndTables (the above + tidy tables)
 *
 * Known differences from the VBA version are documented in
 * addin/office-js/README.md.
 */

(function () {
  "use strict";

  var btnText, btnAll, statusEl, progressEl;

  Office.onReady(function (info) {
    btnText = document.getElementById("btn-clean-text");
    btnAll = document.getElementById("btn-clean-all");
    statusEl = document.getElementById("status");
    progressEl = document.getElementById("progress");

    if (info.host !== Office.HostType.Word) {
      setStatus("StyleSweep only runs inside Microsoft Word.");
      return;
    }
    btnText.disabled = false;
    btnAll.disabled = false;
    setStatus("Ready. Pick an action above.");

    btnText.addEventListener("click", function () { run(false); });
    btnAll.addEventListener("click", function () { run(true); });
  });

  function setStatus(msg) { statusEl.textContent = msg; }

  function setProgress(done, total) {
    if (total > 0) {
      progressEl.hidden = false;
      progressEl.max = total;
      progressEl.value = done;
    } else {
      progressEl.hidden = true;
    }
  }

  function setBusy(busy) {
    btnText.disabled = busy;
    btnAll.disabled = busy;
  }

  async function run(includeTables) {
    setBusy(true);
    try {
      await cleanText();
      var skipped = 0;
      if (includeTables) {
        setStatus("Tidying tables…");
        skipped = await tidyTables();
      }
      setStatus("Done." +
        (skipped ? " " + skipped + " table" + (skipped === 1 ? "" : "s") +
          " could not be fully tidied." : "") +
        " To go back, press Undo (Ctrl+Z) until the changes are gone.");
    } catch (err) {
      console.error(err);
      setStatus("Stopped with an error: " + (err.message || err));
    } finally {
      setProgress(0, 0);
      setBusy(false);
    }
  }

  /* Reapply the Normal style to Normal/unstyled body paragraphs while
   * preserving word-level bold and italic. Processes one paragraph at a
   * time so range references stay valid across the style change. */
  async function cleanText() {
    await Word.run(async function (context) {
      var paragraphs = context.document.body.paragraphs;
      paragraphs.load("items/style,items/styleBuiltIn,items/text,items/tableNestingLevel");
      await context.sync();

      var targets = paragraphs.items.filter(function (p) {
        var builtIn = p.styleBuiltIn;
        var isNormal =
          builtIn === Word.BuiltInStyleName.normal ||
          builtIn === "Normal" ||
          p.style === "Normal" ||
          !p.style;
        var inTable = p.tableNestingLevel && p.tableNestingLevel > 0;
        return isNormal && !inTable && p.text.trim().length > 0;
      });

      var total = targets.length;
      setStatus("Cleaning " + total + " paragraph" + (total === 1 ? "" : "s") + "…");

      for (var i = 0; i < total; i++) {
        var para = targets[i];

        // 1. Record bold/italic per word.
        var before = para.getTextRanges([" "], true);
        before.load("items/font/bold,items/font/italic");
        await context.sync();
        var codes = before.items.map(readFormat);

        // Words that are only partly bold or italic (font.bold is null, as in
        // "**Note**:") are recorded character by character instead.
        var partial = [];
        before.items.forEach(function (r, w) {
          if (r.font.bold === null || r.font.italic === null) {
            partial.push({ word: w, chars: loadCharacters(r) });
          }
        });
        if (partial.length > 0) {
          await context.sync();
          partial.forEach(function (p) { p.codes = p.chars.items.map(readFormat); });
        }

        // 2. Reapply the Normal style (this is what wipes formatting).
        para.styleBuiltIn = Word.BuiltInStyleName.normal;
        await context.sync();

        // 3. Restore bold/italic on freshly fetched word ranges.
        var after = para.getTextRanges([" "], true);
        after.load("items");
        await context.sync();
        restoreFormat(after.items, codes);
        var redo = partial.filter(function (p) { return p.word < after.items.length; });
        if (redo.length > 0) {
          redo.forEach(function (p) { p.chars = loadCharacters(after.items[p.word]); });
          await context.sync();
          redo.forEach(function (p) { restoreFormat(p.chars.items, p.codes); });
        }
        await context.sync();

        setProgress(i + 1, total);
      }
    });
  }

  function readFormat(range) {
    return { b: range.font.bold === true, i: range.font.italic === true };
  }

  function restoreFormat(ranges, codes) {
    var n = Math.min(ranges.length, codes.length);
    for (var k = 0; k < n; k++) {
      if (codes[k].b) ranges[k].font.bold = true;
      if (codes[k].i) ranges[k].font.italic = true;
    }
  }

  /* One range per character: "?" is Word's any-character wildcard. */
  function loadCharacters(range) {
    var chars = range.search("?", { matchWildcards: true });
    chars.load("items/font/bold,items/font/italic");
    return chars;
  }

  /* Apply the StyleSweep table look to every table: 8 pt text with 12 pt
   * exact spacing, light-grey borders, grey repeating header row, tight
   * cell padding. Applied as direct formatting (the JS API cannot create
   * reusable named styles on all platforms). Returns how many tables could
   * not be fully tidied. */
  async function tidyTables() {
    return Word.run(async function (context) {
      var skipped = 0;
      var tables = context.document.body.tables;
      tables.load("items");
      await context.sync();

      var total = tables.items.length;
      for (var t = 0; t < total; t++) {
        var tbl = tables.items[t];
        try {
          tbl.styleBuiltIn = Word.BuiltInStyleName.tableGrid;
          tbl.headerRowCount = 1;
          tbl.alignment = Word.Alignment.left;

          // Borders: thin light grey inside and out.
          ["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"]
            .forEach(function (loc) {
              var b = tbl.getBorder(Word.BorderLocation[loc]);
              b.type = Word.BorderType.single;
              b.color = "#D3D3D3";
              b.width = 0.5;
            });

          // Tight cell padding (points).
          tbl.setCellPadding(Word.CellPaddingLocation.top, 0);
          tbl.setCellPadding(Word.CellPaddingLocation.bottom, 0);
          tbl.setCellPadding(Word.CellPaddingLocation.left, 2);
          tbl.setCellPadding(Word.CellPaddingLocation.right, 2);

          // Compact text throughout the table.
          var rng = tbl.getRange("Whole");
          rng.font.size = 8;

          var paras = rng.paragraphs;
          paras.load("items");
          await context.sync();
          paras.items.forEach(function (p) {
            p.lineSpacing = 12;     // exact 12 pt
            p.spaceAfter = 0;
            p.spaceBefore = 0;
          });

          // Grey header row.
          var rows = tbl.rows;
          rows.load("items");
          await context.sync();
          if (rows.items.length > 0) {
            var headerCells = rows.items[0].cells;
            headerCells.load("items");
            await context.sync();
            headerCells.items.forEach(function (c) {
              c.shadingColor = "#C6C6C6";
              c.verticalAlignment = Word.VerticalAlignment.top;
            });
          }

          await context.sync();
        } catch (e) {
          // One awkward table shouldn't stop the rest.
          skipped++;
          console.warn("Skipped a table:", e);
        }
        setProgress(t + 1, total);
      }
      return skipped;
    });
  }
})();
