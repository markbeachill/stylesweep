/* Runs docs/addin/taskpane.js against a small stand-in for the Word API.
 * No dependencies: node --test tests/taskpane.test.js */
"use strict";
const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = fs.readFileSync(path.join(__dirname, "../docs/addin/taskpane.js"), "utf8");
const BORDERS = ["Top", "Left", "Bottom", "Right", "InsideHorizontal", "InsideVertical"];

// Text is a list of { c, bold, italic } characters shared by every range.
function range(chars) {
  const flag = (name) => ({
    get() {
      const on = chars.filter((ch) => ch[name]).length;
      return on === 0 ? false : on === chars.length ? true : null;
    },
    set(v) { chars.forEach((ch) => { ch[name] = v; }); },
  });
  return {
    font: Object.defineProperties({}, { bold: flag("bold"), italic: flag("italic") }),
    search(what, options) {
      assert.deepEqual([what, options.matchWildcards], ["?", true]);
      return { load() {}, items: chars.map((ch) => range([ch])) };
    },
  };
}

function paragraph(runs, style = "Normal") {
  const chars = runs.flatMap(([text, f = ""]) =>
    [...text].map((c) => ({ c, bold: f.includes("b"), italic: f.includes("i") })));
  return {
    chars, style, styleBuiltIn: style, tableNestingLevel: 0, text: chars.map((ch) => ch.c).join(""),
    getTextRanges() {
      const words = [[]];
      chars.forEach((ch) => { ch.c === " " ? words.push([]) : words.at(-1).push(ch); });
      return { load() {}, items: words.filter((w) => w.length).map(range) };
    },
    show: () => chars.map((ch) => (ch.bold && ch.italic ? "X" : ch.bold ? "B" : ch.italic ? "I" : ".")).join(""),
  };
}

function table(fail) {
  const t = {
    borders: {},
    queued: false,
    getBorder(loc) { t.queued = true; return (t.borders[loc] = {}); },
    setCellPadding() {},
    getRange: () => ({ font: {}, paragraphs: { load() {}, items: [] } }),
    rows: { load() {}, items: [] },
    // Like Word, report bad values only when the batch is sent.
    check() {
      if (!t.queued) return;
      t.queued = false;
      if (fail) throw new Error("GeneralException");
      for (const loc of Object.keys(t.borders)) {
        if (!BORDERS.includes(loc)) throw new Error("InvalidArgument: " + loc);
      }
    },
  };
  return t;
}

async function click(button, { paragraphs = [], tables = [] }) {
  const elements = {};
  for (const id of ["btn-clean-text", "btn-clean-all", "status", "progress"]) {
    elements[id] = { addEventListener(_, fn) { this.click = fn; }, disabled: true };
  }
  paragraphs.forEach((p) => {
    // Reapplying Normal wipes direct bold and italic.
    Object.defineProperty(p, "styleBuiltIn", {
      get: () => p.style,
      set() { p.chars.forEach((ch) => { ch.bold = ch.italic = false; }); },
    });
  });
  const context = {
    document: { body: { paragraphs: { load() {}, items: paragraphs }, tables: { load() {}, items: tables } } },
    async sync() { tables.forEach((t) => t.check()); },
  };
  const locations = Object.fromEntries(BORDERS.map((b) => [b[0].toLowerCase() + b.slice(1), b]));
  let ready;
  vm.runInNewContext(source, {
    console: { error() {}, warn() {} },
    document: { getElementById: (id) => elements[id] },
    Office: { HostType: { Word: "Word" }, onReady(fn) { ready = fn({ host: "Word" }); } },
    Word: {
      run: (fn) => fn(context),
      BuiltInStyleName: { normal: "Normal", tableGrid: "TableGrid" },
      Alignment: { left: "Left" }, BorderType: { single: "Single" }, BorderLocation: locations,
      CellPaddingLocation: { top: "Top", bottom: "Bottom", left: "Left", right: "Right" },
      VerticalAlignment: { top: "Top" },
    },
  });
  await ready;
  elements[button].click();
  while (elements[button].disabled) await new Promise(setImmediate);
  return elements.status.textContent;
}

test("whole bold, italic and bold-italic words survive", async () => {
  const p = paragraph([["a "], ["bold", "b"], [" "], ["it", "i"], [" "], ["both", "bi"]]);
  await click("btn-clean-text", { paragraphs: [p] });
  assert.equal(p.show(), "..BBBB.II.XXXX");
});

test("partly formatted words survive", async () => {
  const p = paragraph([["Note", "b"], [": un"], ["believ", "i"], ["able"]]);
  await click("btn-clean-text", { paragraphs: [p] });
  assert.equal(p.show(), "BBBB....IIIIII....");
});

test("paragraphs in other styles are left alone", async () => {
  const p = paragraph([["Title", "b"]], "Heading1");
  await click("btn-clean-text", { paragraphs: [p] });
  assert.equal(p.show(), "BBBBB");
});

test("tables get borders at locations Word recognises", async () => {
  const t = table();
  const status = await click("btn-clean-all", { tables: [t] });
  assert.deepEqual(Object.keys(t.borders).sort(), [...BORDERS].sort());
  assert.doesNotMatch(status, /could not/);
});

test("a table that fails is reported and does not stop the rest", async () => {
  const good = table();
  const bad = table(true);
  const status = await click("btn-clean-all", { tables: [bad, good] });
  assert.match(status, /1 table could not be fully tidied/);
});
