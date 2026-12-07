// Text from outside the extension (a file, sheet, member or defined name; an error's message;
// a tool's output) as a notification or the status bar shows it. No Node.js or VS Code imports:
// any part of the extension can use it.

/**
 * Characters a notification must not show as they are: control characters (line breaks among
 * them), the line and paragraph separators, a surrogate without its pair, and every format
 * character (direction overrides, isolates and marks, zero-width spaces, the byte order mark, tag
 * characters) except three that only join or break words and hide nothing: the zero-width
 * non-joiner and joiner (Persian and Indic names, emoji sequences) and the soft hyphen.
 */
const UNSAFE = /[\p{Cc}\p{Cs}\u2028\u2029]|(?![\u00ad\u200c\u200d])\p{Cf}/gu;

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

/**
 * A file's name as a notification shows it: what follows the last "/" of its URI path (VS Code
 * writes "/" on every system, and a "\\" there is part of a name), cleaned and cut to 80
 * characters (see shownText).
 */
export function shownName(path: string): string {
  return lastSegment(path, /\//);
}

/** An archive member's name as a notification shows it: as shownName, and "\\" also ends a folder, as the extension reads member paths when it writes them out. */
export function shownMember(path: string): string {
  return lastSegment(path, /[\\/]/);
}

function lastSegment(path: string, separator: RegExp): string {
  const segments = path.split(separator).filter((x) => x !== "");
  return shownText(segments[segments.length - 1] ?? path, 80);
}

/**
 * A member path inside a message, cleaned, and over `max` characters shortened in its middle, so
 * its start and its name stay and so does the reason that follows it in the message.
 */
export function shownPath(path: string, max = 120): string {
  const clean = shownText(path, Infinity);
  const chars = [...clean];
  if (chars.length <= max) return clean;
  const head = Math.floor((max - 3) / 3);
  return `${chars.slice(0, head).join("")}...${chars.slice(chars.length - (max - 3 - head)).join("")}`;
}

/** Text for the status bar, which shows "$(name)" as an icon: "$(" is broken by a zero-width space. */
export function statusText(text: string): string {
  return text.replace(/\$\(/g, "$\u200b(");
}

/** An error's message as a notification shows it: cleaned and cut to 300 characters (see shownText). */
export function shownError(err: unknown): string {
  return shownText(err instanceof Error ? err.message : String(err), 300);
}
