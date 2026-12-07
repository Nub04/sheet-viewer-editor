"use strict";
// CSV and TSV reading edge cases (src/sheet/csv.ts through dist/workbook.js).
// Each file must read into the same fields as before and save back unchanged.
const test = require("node:test");
const { readModel } = require("./helpers/read-model");
const assert = require("node:assert/strict");
const wb = require("../dist/workbook.js");

const enc = (s) => new TextEncoder().encode(s);
const rowsOf = (s, type = "csv") => readModel(enc(s), type).sheets[0].cells;

const CASES = [
  ["", [[""]]],
  ["\n", [[""]]],
  ["a", [["a"]]],
  ["a,", [["a", ""]]],
  ["a,\n", [["a", ""]]],
  ["a\r", [["a"], [""]]],
  ["a\rb", [["a"], ["b"]]],
  ["a\r\nb\r\n", [["a"], ["b"]]],
  ["a\n\n", [["a"], [""]]],
  ['""', [[""]]],
  ['"a""b",c', [['a"b', "c"]]],
  ['"x\ny",z\n', [["x\ny", "z"]]],
  ['"ab"cd,e', [["abcd", "e"]]],
  ['a"b,"c', [['a"b', "c"]]],
  ['"open,ended\n', [["open,ended\n"]]],
  ['""""', [['"']]],
  ["﻿h1,h2\r\n1,2", [["h1", "h2"], ["1", "2"]]],
  [",,\n", [["", "", ""]]],
  ["é,\u{1F600}\n", [["é", "\u{1F600}"]]],
  ['"a"\r', [["a"], [""]]],
];

test("CSV fields read the same for quotes, line endings and the end of the file", () => {
  for (const [text, rows] of CASES) assert.deepEqual(rowsOf(text), rows, JSON.stringify(text));
});

test("TSV splits on tabs only, and a quoted tab stays in its field", () => {
  assert.deepEqual(rowsOf('a\t"b\tc"\td,e\n', "tsv"), [["a", "b\tc", "d,e"]]);
});

test("a CSV saved without edits is byte-for-byte the file it was read from", () => {
  for (const text of ["a,b\r\n1,2\r\n", "﻿x,y\n1,2", '"q,1","r""2"\n', "a\n\n", ",,\n"]) {
    const model = readModel(enc(text), "csv");
    assert.deepEqual(wb.serializeModel(model).bytes, enc(text), JSON.stringify(text));
  }
});
