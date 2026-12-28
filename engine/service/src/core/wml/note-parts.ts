// The footnotes and endnotes parts (ECMA-376 Part 1): what a new note needs to know of them. Each is related from
// the main part; a new one holds Word's separator and continuation separator, ids -1 and 0 as Word writes them.
import type { PartName } from "@agentic-office/types";
import { appendToRoot } from "../opc/edits.ts";
import type { StyleSheet } from "../styles/index.ts";
import { attributesOf, elementRange, spliceXml, tagName, TOKEN, type XmlSplice } from "../xml/index.ts";
import type { WDoc } from "./model.ts";
import { attr, child, children, type Named } from "./names.ts";

export interface NotePartKind {
  readonly kind: "fn" | "en";
  readonly rel: "footnotes" | "endnotes";
  readonly relType: string;
  readonly contentType: string;
  readonly file: string;
  /** Local names: the part's root, one note, its reference in a story, its own mark. */
  readonly root: string;
  readonly note: string;
  readonly reference: string;
  readonly mark: string;
  /** Word's built-in style names, lower case, and their usual ids. */
  readonly textStyle: readonly [string, string];
  readonly referenceStyle: readonly [string, string];
}

const ML = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export const NOTE_PARTS: { readonly fn: NotePartKind; readonly en: NotePartKind } = {
  fn: {
    kind: "fn",
    rel: "footnotes",
    relType: `${REL}/footnotes`,
    contentType: `${ML}.footnotes+xml`,
    file: "footnotes",
    root: "footnotes",
    note: "footnote",
    reference: "footnoteReference",
    mark: "footnoteRef",
    textStyle: ["footnote text", "FootnoteText"],
    referenceStyle: ["footnote reference", "FootnoteReference"],
  },
  en: {
    kind: "en",
    rel: "endnotes",
    relType: `${REL}/endnotes`,
    contentType: `${ML}.endnotes+xml`,
    file: "endnotes",
    root: "endnotes",
    note: "endnote",
    reference: "endnoteReference",
    mark: "endnoteRef",
    textStyle: ["endnote text", "EndnoteText"],
    referenceStyle: ["endnote reference", "EndnoteReference"],
  },
};

/** The w:id of every note of the part, separators included. */
export function noteIdsIn(n: Named, kind: NotePartKind): number[] {
  const out: number[] = [];
  for (let i = 0; i < n.t.count; i++)
    if (n.name[i] === `w:${kind.note}`) {
      const id = Number.parseInt(attr(n, i, "w", "id") ?? "", 10);
      if (Number.isFinite(id)) out.push(id);
    }
  return out;
}

const NOTE_ELEMENTS: Readonly<Record<string, "fn" | "en">> = {
  "w:footnote": "fn",
  "w:footnoteReference": "fn",
  "w:endnote": "en",
  "w:endnoteReference": "en",
};

/** Each normal note's w:id, in part order. */
function heldIds(n: Named, kind: NotePartKind): string[] {
  return children(n, n.t.root).flatMap((c) =>
    n.name[c] === `w:${kind.note}` && (attr(n, c, "w", "type") ?? "normal") === "normal"
      ? [attr(n, c, "w", "id") ?? ""]
      : [],
  );
}

/** The ids of a kind's notes in the order their references stand in, as their numbers count them. */
const inReferenceOrder = (wdoc: WDoc, scope: "fn" | "en"): string[] =>
  [...wdoc.noteNumbers]
    .filter(([key]) => key.startsWith(`${scope}:`))
    .sort((a, b) => a[1] - b[1])
    .map(([key]) => key.slice(3));

/**
 * The parts of `wdoc` whose text changes when each kind of note a write added to, took from its part or put in another
 * order since `was` takes its ids in reference order, as Word writes them on save: the note numbered k takes the k-th
 * lowest id of its kind's notes, in its part and at each reference. LibreOffice pairs the k-th reference with the note
 * of the k-th lowest id, whatever id the reference names. Separators keep theirs, and so does a kind whose ids are not
 * distinct integers, or whose references stand as they did: a file whose ids are out of order goes back as it came.
 * Empty when no id moves.
 */
export function idsInOrder(was: WDoc, wdoc: WDoc): { part: PartName; text: string }[] {
  const moves = new Map<string, string>();
  for (const s of wdoc.stories) {
    if (s.scope !== "fn" && s.scope !== "en") continue;
    const held = heldIds(s.named, NOTE_PARTS[s.scope]);
    const story = was.stories.find((x) => x.scope === s.scope);
    const before = story === undefined ? [] : heldIds(story.named, NOTE_PARTS[s.scope]);
    const order = inReferenceOrder(wdoc, s.scope);
    const had = inReferenceOrder(was, s.scope);
    const common = (a: readonly string[], b: readonly string[]): string =>
      a.filter((id) => b.includes(id)).join();
    const stands = common(order, had) === common(had, order);
    if (stands && held.length === before.length && held.every((id) => before.includes(id))) continue;
    if (new Set(held).size !== held.length || !held.every((id) => /^-?[0-9]+$/u.test(id))) continue;
    const numbered = order.filter((id) => held.includes(id));
    const ids = held.map(Number).sort((a, b) => a - b);
    [...numbered, ...held.filter((id) => !numbered.includes(id))].forEach((id, k) => {
      const to = String(ids[k]);
      if (to !== id) moves.set(`${s.scope}:${id}`, to);
    });
  }
  if (moves.size === 0) return [];
  const out: { part: PartName; text: string }[] = [];
  for (const part of new Set(wdoc.stories.map((s) => s.part))) {
    const n = wdoc.stories.find((s) => s.part === part)?.named;
    if (n === undefined) continue;
    const splices: XmlSplice[] = [];
    for (let i = 0; i < n.t.count; i++) {
      const kind = NOTE_ELEMENTS[n.name[i] ?? ""];
      const to = moves.get(`${kind}:${attr(n, i, "w", "id")}`);
      if (
        kind === undefined ||
        to === undefined ||
        (attr(n, i, "w", "type") ?? "normal") !== "normal"
      )
        continue;
      const id = attributesOf(n.t, i).find(
        (a) => a.name.endsWith(":id") && n.scope[i]?.get(a.name.slice(0, -3)) === "w",
      );
      if (id !== undefined) splices.push({ from: id.valueStart, to: id.valueEnd, text: to });
    }
    if (splices.length > 0) out.push({ part, text: spliceXml(n.t.source, splices) });
  }
  return out;
}

/** CT_Settings' children from w:endnotePr on, in schema order (ECMA-376 Part 1 17.15.1.78). */
const AFTER_NOTES = [
  "endnotePr",
  "compat",
  "docVars",
  "rsids",
  "mathPr",
  "attachedSchema",
  "themeFontLang",
  "clrSchemeMapping",
  "doNotIncludeSubdocsInStats",
  "doNotAutoCompressPictures",
  "forceUpgrade",
  "captions",
  "readModeInkLockDown",
  "smartTagType",
  "schemaLibrary",
  "shapeDefaults",
  "doNotEmbedSmartTags",
  "decimalSymbol",
  "listSeparator",
];

/** `text` as the last children of element `at`. */
function within(n: Named, at: number, text: string): XmlSplice[] {
  if (n.t.kind[at] !== TOKEN.empty) {
    const end = n.t.start[n.t.pair[at] ?? at] ?? 0;
    return [{ from: end, to: end, text }];
  }
  const { from, to } = elementRange(n.t, at);
  const open = n.t.source.slice(from, to).replace(/\s*\/>$/u, ">");
  return [{ from, to, text: `${open}${text}</${tagName(n.t, at)}>` }];
}

/**
 * The settings part's text with a w:footnotePr or w:endnotePr naming the separators -1 and 0 for each kind given that it
 * lacks, as Word writes them once a document has notes; null when it lacks none.
 */
export function settingsWithNotes(n: Named, kinds: readonly NotePartKind[]): string | null {
  const root = n.t.root;
  const prefix = /^([^:]+):/u.exec(tagName(n.t, root))?.[1] ?? "w";
  const el = (local: string): string => `${prefix}:${local}`;
  const kids = children(n, root);
  const sep = (note: string, id: number): string => `<${el(note)} ${el("id")}="${id}"/>`;
  const splices: XmlSplice[] = [];
  // By the child each goes before (-1: the end), footnotePr before endnotePr where both go at one place.
  const before = new Map<number, string>();
  for (const k of [NOTE_PARTS.fn, NOTE_PARTS.en].filter((x) => kinds.includes(x))) {
    const pr = `${k.note}Pr`;
    const own = kids.find((c) => n.name[c] === `w:${pr}`);
    if (own !== undefined) {
      if (child(n, own, `w:${k.note}`) < 0) splices.push(...within(n, own, `${sep(k.note, -1)}${sep(k.note, 0)}`));
      continue;
    }
    const later = AFTER_NOTES.slice(k.kind === "fn" ? 0 : 1).map((l) => `w:${l}`);
    const next = kids.find((c) => later.includes(n.name[c] ?? "")) ?? -1;
    before.set(next, `${before.get(next) ?? ""}<${el(pr)}>${sep(k.note, -1)}${sep(k.note, 0)}</${el(pr)}>`);
  }
  for (const [next, text] of before) {
    const at = n.t.start[next] ?? 0;
    splices.push(next < 0 ? appendToRoot(n.t, text) : { from: at, to: at, text });
  }
  if (splices.length === 0) return null;
  return spliceXml(
    n.t.source,
    splices.sort((a, b) => a.from - b.from),
  );
}

/** The style a sheet defines under a built-in name or its usual id, or null. */
export function styleNamed(
  sheet: StyleSheet,
  [name, id]: readonly [string, string],
  type: string,
): string | null {
  for (const s of sheet.byId.values())
    if (s.type === type && (s.name?.toLowerCase() === name || s.id === id)) return s.id;
  return null;
}

/** The note text and note reference styles, when the sheet defines them. */
export function noteStyles(
  sheet: StyleSheet,
  kind: NotePartKind,
): { readonly text: string | null; readonly reference: string | null } {
  return {
    text: styleNamed(sheet, kind.textStyle, "paragraph"),
    reference: styleNamed(sheet, kind.referenceStyle, "character"),
  };
}
