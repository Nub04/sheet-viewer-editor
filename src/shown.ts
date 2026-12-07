// Text from outside the extension (a file, sheet, member or defined name; an error's message;
// a tool's output) as a notification or the status bar shows it. No Node.js or VS Code imports:
// any part of the extension can use it.

/**
 * Characters a notification must not show as they are: control and format characters (line
 * breaks, direction overrides and marks, zero-width characters), the line and paragraph
 * separators, and a surrogate without its pair.
 */
const UNSAFE = /[\p{Cc}\p{Cf}\p{Cs}\u2028\u2029]/gu;

/**
 * `text` as a notification shows it safely: each character of UNSAFE becomes "?", and "[" and
 * "]" become "(" and ")", so nothing forms a Markdown link (VS Code's notifications run
 * "[text](command:...)" links). Cut to `max` characters, counted as code points so a cut never
 * splits a character in two, with "..." in place of the rest.
 */
export function shownText(text: string, max: number): string {
  // A character takes at most two UTF-16 units: this keeps more than `max` of them, so a long
  // text (a tool's output) is not cleaned whole.
  const rough = Number.isFinite(max) && text.length > 2 * max + 2 ? text.slice(0, 2 * max + 2) : text;
  const clean = rough.replace(UNSAFE, "?").replace(/\[/g, "(").replace(/\]/g, ")");
  if (clean.length <= max) return clean;
  let count = 0;
  let end = 0;
  let cutAt = 0;
  for (const c of clean) {
    count++;
    if (count === max - 2) cutAt = end;
    end += c.length;
    if (count > max) return `${clean.slice(0, cutAt)}...`;
  }
  return clean;
}

/** A file's or member's name as a notification shows it: the last segment of `path`, cleaned and cut to 80 characters (see shownText). */
export function shownName(path: string): string {
  const segments = path.split(/[\\/]/).filter((x) => x !== "");
  return shownText(segments[segments.length - 1] ?? path, 80);
}

/** An error's message as a notification shows it: cleaned and cut to 300 characters (see shownText). */
export function shownError(err: unknown): string {
  return shownText(err instanceof Error ? err.message : String(err), 300);
}
