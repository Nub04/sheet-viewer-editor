// Typed-but-unsaved text of the Word "Edit text" panel. Pure functions with no
// imports, so the webview bundles them without pulling in host code, and the
// tests reach them through dist/docxedit.js (edit.ts re-exports this module).

/** One paragraph as the panel needs it. */
export interface ListedParagraph {
  i: number;
  text: string;
  lock: boolean;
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
}

/** A typed edit for paragraph `i` of `paras`, with its context. */
export function typedEdit(paras: readonly ListedParagraph[], i: number, value: string): TypedEdit {
  return {
    i,
    orig: paras[i].text,
    prev: i > 0 ? paras[i - 1].text : null,
    next: i + 1 < paras.length ? paras[i + 1].text : null,
    value,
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
 * edit goes back to its own index. Otherwise an edit is placed only where the
 * paragraph and both its neighbours still have their original texts, and only
 * when exactly one paragraph matches. An empty or repeated paragraph whose
 * surroundings changed is therefore never guessed at.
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
  (e.next === null || typeof e.next === "string");

/** Reads a draft back from the webview state, ignoring anything malformed. */
export function readDraft(value: unknown): Draft | undefined {
  if (!value || typeof value !== "object") return undefined;
  const { digest, edits, stray } = value as Record<string, unknown>;
  if (typeof digest !== "string" || !Array.isArray(edits)) return undefined;
  const draft: Draft = {
    digest,
    edits: edits.filter(isTypedEdit),
    stray: Array.isArray(stray) ? stray.filter(isTypedEdit) : [],
  };
  return draft.edits.length + draft.stray.length > 0 ? draft : undefined;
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
