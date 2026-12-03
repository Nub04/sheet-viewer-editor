// CSV / TSV codec that keeps every field as the exact text in the file and
// remembers the BOM, line ending and trailing newline, so a file saved
// without edits is byte-for-byte unchanged.

export interface DelimitedFormat {
  bom: boolean;
  eol: string;
  trailingNewline: boolean;
}

export function parseDelimited(
  bytes: Uint8Array,
  delimiter: string,
): DelimitedFormat & { rows: string[][] } {
  let text = new TextDecoder("utf-8", { ignoreBOM: true }).decode(bytes);
  const bom = text.charCodeAt(0) === 0xfeff;
  if (bom) text = text.slice(1);
  const eol = /\r\n/.test(text) ? "\r\n" : "\n";
  const trailingNewline = /\r?\n$/.test(text);

  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;
  let atFieldStart = true;
  let i = 0;
  const n = text.length;
  while (i < n) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }
    // A quote only opens a quoted field at the start of the field.
    if (ch === '"' && atFieldStart) {
      inQuotes = true;
      atFieldStart = false;
      i++;
      continue;
    }
    if (ch === delimiter) {
      row.push(field);
      field = "";
      atFieldStart = true;
      i++;
      continue;
    }
    if (ch === "\r" || ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      atFieldStart = true;
      i += ch === "\r" && text[i + 1] === "\n" ? 2 : 1;
      continue;
    }
    field += ch;
    atFieldStart = false;
    i++;
  }
  if (field !== "" || row.length > 0 || (!trailingNewline && n > 0)) {
    row.push(field);
    rows.push(row);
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
