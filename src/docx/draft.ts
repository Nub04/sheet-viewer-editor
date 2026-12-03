// Typed-but-unsaved text of the Word "Edit text" panel. Pure functions with no
// imports, so the webview bundles them without pulling in host code, and the
// tests reach them through dist/docxedit.js (edit.ts re-exports this module).

/** Characters XML 1.0 forbids. Text pasted from Word can carry them (for example vertical tabs). */
const ILLEGAL_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

/**
 * Line endings become "\n" (the model's line break) and illegal characters are
 * dropped. The host applies this to saved text; the panel uses it to recognise
 * text that a save already wrote.
 */
export const normalizeNewText = (text: string) => text.replace(/\r\n?/g, "\n").replace(ILLEGAL_XML_CHARS, "");

/** One paragraph as the panel needs it. */
export interface ListedParagraph {
  i: number;
  text: string;
  lock: boolean;
  /** Word's paragraph id (w14:paraId), when the file has one. It stays with the paragraph when others are added or removed. */
  id?: string;
}

/**
 * Text the user typed into one paragraph, with the paragraph's original text
 * and its neighbours' original texts, so the edit can be found again after the
 * list is reloaded from a file that changed.
 */
export interface TypedEdit {
  i: number;
  orig: string;
  /** Original text of the paragraph before, or null at the start of the document. */
  prev: string | null;
  /** Original text of the paragraph after, or null at the end of the document. */
  next: string | null;
  value: string;
  /** The paragraph's Word id, when the listing had one. */
  id?: string;
  /**
   * True when no other paragraph of the listing the edit was typed in had the
   * same text between the same neighbours. Only such an edit is ever placed by
   * its context: in a repeated block (a signature line, an empty table cell)
   * the context does not say which copy was meant.
   */
  unique?: boolean;
}

/** A save the panel posted: the digest it was listed from and the texts it sent. */
export interface PostedSave {
  digest: string;
  edits: Record<string, string>;
}

/** What the panel keeps in the webview state, so typed text survives a tab switch. */
export interface Draft {
  /** Digest of the file the edits were typed against. */
  digest: string;
  edits: TypedEdit[];
  /**
   * Edits that could not be matched to a paragraph after an earlier reload.
   * They belong to no particular file, so they are only ever matched by context.
   */
  stray: TypedEdit[];
  /**
   * A save posted from these edits whose reply had not arrived when the draft
   * was stored. If the page reloads meanwhile, the next listing shows whether
   * the save landed, so its text is not carried over a second time.
   */
  posted?: PostedSave;
}

const textAt = (paras: readonly ListedParagraph[], j: number): string | null => (j >= 0 && j < paras.length ? paras[j].text : null);

/** True when paragraph `i` is the only one with its text between its neighbours' texts. */
export function contextIsUnique(paras: readonly ListedParagraph[], i: number): boolean {
  const text = paras[i].text;
  const prev = textAt(paras, i - 1);
  const next = textAt(paras, i + 1);
  for (let j = 0; j < paras.length; j++) {
    if (j !== i && paras[j].text === text && textAt(paras, j - 1) === prev && textAt(paras, j + 1) === next) return false;
  }
  return true;
}

/**
 * A typed edit for paragraph `i` of `paras`, with its context. `unique` may be
 * passed when the caller has it cached; it is computed otherwise.
 */
export function typedEdit(paras: readonly ListedParagraph[], i: number, value: string, unique = contextIsUnique(paras, i)): TypedEdit {
  const id = paras[i].id;
  return {
    i,
    orig: paras[i].text,
    prev: textAt(paras, i - 1),
    next: textAt(paras, i + 1),
    value,
    unique,
    ...(id ? { id } : {}),
  };
}

export interface CarryResult {
  /** New paragraph index -> typed text. */
  placed: Map<number, string>;
  /** New paragraph index -> the edit placed there. */
  placedEdits: Map<number, TypedEdit>;
  /** Edits that could not be matched to exactly one paragraph. They are shown, not applied. */
  unplaced: TypedEdit[];
}

/**
 * Put typed edits back onto a freshly listed set of paragraphs.
 *
 * When the file is the one the edits were typed against (`sameFile`), each
 * edit goes back to its own index. Otherwise an edit with a Word paragraph id
 * that the new listing has goes to that paragraph, if its text is still the
 * original. Without one, an edit is placed only if its context was unique when
 * it was typed, the paragraph and both its neighbours still have their
 * original texts, and exactly one paragraph matches. An empty or repeated
 * paragraph is therefore never guessed at.
 */
export function carryEdits(edits: readonly TypedEdit[], paras: readonly ListedParagraph[], sameFile: boolean): CarryResult {
  const placed = new Map<number, string>();
  const placedEdits = new Map<number, TypedEdit>();
  const unplaced: TypedEdit[] = [];
  const claimed = new Map<number, number>(); // paragraph index -> how many edits matched it
  const targets: (number | undefined)[] = edits.map((edit) => {
    const target = sameFile ? sameIndex(edit, paras) : uniqueMatch(edit, paras);
    if (target !== undefined) claimed.set(target, (claimed.get(target) ?? 0) + 1);
    return target;
  });
  edits.forEach((edit, k) => {
    const target = targets[k];
    if (target === undefined || claimed.get(target) !== 1) unplaced.push(edit);
    else {
      placed.set(target, edit.value);
      placedEdits.set(target, edit);
    }
  });
  return { placed, placedEdits, unplaced };
}

function sameIndex(edit: TypedEdit, paras: readonly ListedParagraph[]): number | undefined {
  const p = paras[edit.i];
  return p && !p.lock && p.text === edit.orig ? edit.i : undefined;
}

function uniqueMatch(edit: TypedEdit, paras: readonly ListedParagraph[]): number | undefined {
  if (edit.id !== undefined) {
    let byId: number | undefined;
    let count = 0;
    for (let j = 0; j < paras.length; j++) {
      if (paras[j].id === edit.id) {
        byId = j;
        count++;
      }
    }
    // The paragraph is still there: it decides, and a changed text is never matched elsewhere.
    if (count === 1) return paras[byId!].text === edit.orig && !paras[byId!].lock ? byId : undefined;
    if (count > 1) return undefined;
  }
  if (edit.unique !== true) return undefined;
  let found: number | undefined;
  for (let j = 0; j < paras.length; j++) {
    if (paras[j].text !== edit.orig || paras[j].lock) continue;
    const prev = j > 0 ? paras[j - 1].text : null;
    const next = j + 1 < paras.length ? paras[j + 1].text : null;
    if (prev !== edit.prev || next !== edit.next) continue;
    if (found !== undefined) return undefined; // more than one candidate: do not guess
    found = j;
  }
  return found;
}

const isTypedEdit = (e: any): e is TypedEdit =>
  !!e &&
  typeof e === "object" &&
  Number.isInteger(e.i) &&
  typeof e.orig === "string" &&
  typeof e.value === "string" &&
  (e.prev === null || typeof e.prev === "string") &&
  (e.next === null || typeof e.next === "string") &&
  (e.id === undefined || typeof e.id === "string") &&
  (e.unique === undefined || typeof e.unique === "boolean");

const isPostedSave = (p: any): p is PostedSave =>
  !!p &&
  typeof p === "object" &&
  typeof p.digest === "string" &&
  !!p.edits &&
  typeof p.edits === "object" &&
  Object.values(p.edits).every((v) => typeof v === "string");

/** Reads a draft back from the webview state, ignoring anything malformed. */
export function readDraft(value: unknown): Draft | undefined {
  if (!value || typeof value !== "object") return undefined;
  const { digest, edits, stray, posted } = value as Record<string, unknown>;
  if (typeof digest !== "string" || !Array.isArray(edits)) return undefined;
  const draft: Draft = {
    digest,
    edits: edits.filter(isTypedEdit),
    stray: Array.isArray(stray) ? stray.filter(isTypedEdit) : [],
    ...(isPostedSave(posted) ? { posted } : {}),
  };
  return draft.edits.length + draft.stray.length > 0 ? draft : undefined;
}

/**
 * The draft without the edits a posted save already wrote. When the file
 * changed since the save was posted and a posted paragraph now holds the text
 * that was sent for it, that edit was saved (by this save, or by someone who
 * typed the same), so carrying it again would write it twice. The posted
 * record itself is dropped either way: its reply is not coming any more.
 */
export function settlePosted(draft: Draft, paras: readonly ListedParagraph[], digest: string): Draft {
  const { posted, ...rest } = draft;
  if (!posted || posted.digest === digest) return rest;
  const written = (e: TypedEdit) => {
    const sent = posted.edits[e.i];
    return sent === e.value && paras[e.i]?.text === normalizeNewText(sent);
  };
  return { ...rest, edits: draft.edits.filter((e) => !written(e)) };
}

/**
 * Carry a draft onto a fresh listing: its edits by index when the file is the
 * same, by context otherwise, and its stray edits always by context. An index
 * claimed by both is not guessed at.
 */
export function carryDraft(draft: Draft, paras: readonly ListedParagraph[], digest: string): CarryResult {
  const main = carryEdits(draft.edits, paras, draft.digest === digest);
  const stray = carryEdits(draft.stray, paras, false);
  const unplaced = [...main.unplaced, ...stray.unplaced];
  for (const [index, edit] of stray.placedEdits) {
    if (main.placed.has(index)) unplaced.push(edit);
    else {
      main.placed.set(index, edit.value);
      main.placedEdits.set(index, edit);
    }
  }
  return { placed: main.placed, placedEdits: main.placedEdits, unplaced };
}
