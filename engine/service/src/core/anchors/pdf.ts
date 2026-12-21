// A PDF's anchors: fields, text blocks, notes, bookmarks, black boxes and printed places for answers carry anchors,
// kept in the sidecar beside the version. core/pdf/read asks for each one by what it names (PdfAnchorKey) while it
// reads, so the first version's book draws a fresh anchor from Entropy for each key the first time it is asked, and a
// later version's book answers each key from the map its parent version left, inherited exactly (inherit.ts). A mark's
// anchor lives in the session's review state and has no key here.
import type { AnchorId, AnchorMap, Entropy, PdfAnchorEntry } from "@agentic-office/types";
import type { PdfAnchorKey, PdfAnchors } from "../pdf/read/model.ts";
import { AnchorMapMismatch } from "./bind.ts";
import { drawAnchor } from "./mint.ts";

/** The anchors one version's read asked for, and the map they make. */
export interface PdfAnchorBook extends PdfAnchors {
  map(): AnchorMap<PdfAnchorEntry>;
}

// A field, a note and a bookmark are their objects, whose numbers an appended update keeps; a block is its place on
// its page, whose key is the page dictionary's object number.
function keyText(k: PdfAnchorKey): string {
  switch (k.kind) {
    case "field":
    case "note":
    case "bookmark":
      return `${k.kind} ${k.ref}`;
    case "block":
      return `block ${k.page} ${k.block}`;
    case "box":
      return `box ${k.page} ${k.box}`;
    case "place":
      return `place ${k.page} ${k.place}`;
  }
}

function entryKey(e: PdfAnchorEntry): string | null {
  if (e.kind === "block" || e.kind === "box" || e.kind === "place")
    return e.page === null ? null : `${e.kind} ${e.page} ${e.block ?? -1}`;
  return e.kind === "mark" || e.ref === null ? null : `${e.kind} ${e.ref}`;
}

/** The entry that gives `key` this anchor. */
export function pdfEntryOf(key: PdfAnchorKey, anchor: AnchorId): PdfAnchorEntry {
  const none = { format: "pdf", anchor, page: null, ref: null, nm: null, block: null } as const;
  switch (key.kind) {
    case "field":
    case "bookmark":
      return { ...none, kind: key.kind, ref: key.ref };
    case "note":
      return { ...none, kind: "note", page: key.page, ref: key.ref, nm: key.nm };
    case "block":
      return { ...none, kind: "block", page: key.page, block: key.block };
    case "box":
      return { ...none, kind: "box", page: key.page, block: key.box };
    case "place":
      return { ...none, kind: "place", page: key.page, block: key.place };
  }
}

/** The first version's book: each key gets one anchor drawn from Entropy, the first time a read asks for it. */
export function mintPdfAnchors(entropy: Entropy): PdfAnchorBook {
  const byKey = new Map<string, PdfAnchorEntry>();
  const issued = new Set<AnchorId>();
  return {
    anchorOf(key: PdfAnchorKey): AnchorId {
      const k = keyText(key);
      const known = byKey.get(k);
      if (known !== undefined) return known.anchor;
      const anchor = drawAnchor(entropy, issued);
      issued.add(anchor);
      byKey.set(k, pdfEntryOf(key, anchor));
      return anchor;
    },
    map: () => ({ entries: [...byKey.values()], retired: [] }),
  };
}

/**
 * A later version's book: each key answers its entry in `map`. A key the map lacks means the map does not fit the
 * version, a core fault, since the core writes every version and inherits its anchors exactly.
 */
export function bindPdfAnchors(map: AnchorMap<PdfAnchorEntry>): PdfAnchorBook {
  const byKey = new Map<string, AnchorId>();
  for (const e of map.entries) {
    const k = entryKey(e);
    if (k === null) continue;
    if (byKey.has(k)) throw new AnchorMapMismatch(`two anchors name the ${k}`);
    byKey.set(k, e.anchor);
  }
  return {
    anchorOf(key: PdfAnchorKey): AnchorId {
      const anchor = byKey.get(keyText(key));
      if (anchor === undefined) throw new AnchorMapMismatch(`no anchor for the ${keyText(key)}`);
      return anchor;
    },
    map: () => map,
  };
}

/**
 * The book of a file a page list wrote whole: the file's own fields, notes, bookmarks and pages keep their object
 * numbers, so each key `map` holds keeps its anchor; a key it lacks, an attached file's, draws a fresh one. Its map
 * holds the keys the read asked for, so what the list left out is gone from it.
 */
export function carryPdfAnchors(map: AnchorMap<PdfAnchorEntry>, entropy: Entropy): PdfAnchorBook {
  const had = new Map<string, PdfAnchorEntry>();
  for (const e of map.entries) {
    const k = entryKey(e);
    if (k !== null) had.set(k, e);
  }
  const issued = new Set<AnchorId>([
    ...map.entries.map((e) => e.anchor),
    ...map.retired.map((r) => r.anchor),
  ]);
  const asked = new Map<string, PdfAnchorEntry>();
  return {
    anchorOf(key: PdfAnchorKey): AnchorId {
      const k = keyText(key);
      const known = asked.get(k) ?? had.get(k);
      if (known !== undefined) {
        asked.set(k, known);
        return known.anchor;
      }
      const anchor = drawAnchor(entropy, issued);
      issued.add(anchor);
      asked.set(k, pdfEntryOf(key, anchor));
      return anchor;
    },
    map: () => ({ entries: [...asked.values()], retired: map.retired }),
  };
}
