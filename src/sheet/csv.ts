// CSV / TSV codec that keeps every field as the exact text in the file and
// remembers the BOM, line ending and trailing newline, so a file saved
// without edits is byte-for-byte unchanged.

export interface DelimitedFormat {
  bom: boolean;
  eol: string;
  trailingNewline: boolean;
}

const QUOTE = 0x22;
const CR = 0x0d;
const LF = 0x0a;

export function parseDelimited(
  bytes: Uint8Array,
  delimiter: string,
): DelimitedFormat & { rows: string[][] } {
  let text = new TextDecoder("utf-8", { ignoreBOM: true }).decode(bytes);
  const bom = text.charCodeAt(0) === 0xfeff;
  if (bom) text = text.slice(1);
  const eol = /\r\n/.test(text) ? "\r\n" : "\n";
  const trailingNewline = /\r?\n$/.test(text);

  // Fields are cut from the text with slice(): building them a character at a
  // time leaves chains of concatenated strings that cost several times the text.
  const rows: string[][] = [];
  const delim = delimiter.charCodeAt(0);
  let row: string[] = [];
  let i = 0;
  const n = text.length;
  while (i < n) {
    let field: string;
    if (text.charCodeAt(i) === QUOTE) {
      // A quote only opens a quoted field at the start of the field. "" inside is one quote,
      // and text after the closing quote belongs to the field too.
      field = "";
      let start = ++i;
      for (;;) {
        const q = text.indexOf('"', i);
        if (q < 0) {
          // Unterminated: the rest of the file is the field.
          field += text.slice(start);
          i = n;
          break;
        }
        if (text.charCodeAt(q + 1) === QUOTE) {
          field += text.slice(start, q + 1);
          i = start = q + 2;
          continue;
        }
        field += text.slice(start, q);
        i = q + 1;
        break;
      }
      start = i;
      while (i < n) {
        const ch = text.charCodeAt(i);
        if (ch === delim || ch === CR || ch === LF) break;
        i++;
      }
      if (i > start) field += text.slice(start, i);
    } else {
      const start = i;
      while (i < n) {
        const ch = text.charCodeAt(i);
        if (ch === delim || ch === CR || ch === LF) break;
        i++;
      }
      field = text.slice(start, i);
    }
    row.push(field);
    if (i >= n) {
      rows.push(row);
      row = [];
      break;
    }
    const ch = text.charCodeAt(i);
    if (ch === delim) {
      i++;
      // A delimiter at the very end leaves one more, empty, field.
      if (i >= n) {
        row.push("");
        rows.push(row);
        row = [];
      }
      continue;
    }
    rows.push(row);
    row = [];
    i += ch === CR && text.charCodeAt(i + 1) === LF ? 2 : 1;
    // A lone CR at the very end is not a trailing newline: one more, empty, row follows.
    if (i >= n && !trailingNewline) rows.push([""]);
  }
  if (rows.length === 0) rows.push([""]);
  return { rows, bom, eol, trailingNewline };
}

function quoteField(value: string, delimiter: string): string {
  return value.includes('"') || value.includes(delimiter) || value.includes("\n") || value.includes("\r")
    ? '"' + value.replace(/"/g, '""') + '"'
    : value;
}

export function serializeDelimited(rows: string[][], delimiter: string, format: DelimitedFormat): Uint8Array {
  const body = rows.map((r) => r.map((v) => quoteField(v ?? "", delimiter)).join(delimiter)).join(format.eol);
  const text = (format.bom ? "﻿" : "") + body + (format.trailingNewline ? format.eol : "");
  return new TextEncoder().encode(text);
}
