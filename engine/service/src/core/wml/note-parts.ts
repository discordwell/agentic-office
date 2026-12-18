// The footnotes and endnotes parts (ECMA-376 Part 1): what a new note needs to know of them. Each is related from
// the main part; a new one holds Word's separator and continuation separator, ids -1 and 0 as Word writes them.
import { appendToRoot } from "../opc/edits.ts";
import type { StyleSheet } from "../styles/index.ts";
import { spliceXml, tagName, type XmlSplice } from "../xml/index.ts";
import { attr, children, type Named } from "./names.ts";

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

/**
 * The settings part's text with a w:footnotePr or w:endnotePr naming the separators -1 and 0 for each kind given that it
 * lacks, as Word writes them once a document has notes; null when it lacks none.
 */
export function settingsWithNotes(n: Named, kinds: readonly NotePartKind[]): string | null {
  const root = n.t.root;
  const prefix = /^([^:]+):/u.exec(tagName(n.t, root))?.[1] ?? "w";
  const el = (local: string): string => `${prefix}:${local}`;
  const kids = children(n, root);
  // By the child each goes before (-1: the end), footnotePr before endnotePr where both go at one place.
  const before = new Map<number, string>();
  for (const k of [NOTE_PARTS.fn, NOTE_PARTS.en].filter((x) => kinds.includes(x))) {
    const pr = `${k.note}Pr`;
    if (kids.some((c) => n.name[c] === `w:${pr}`)) continue;
    const later = AFTER_NOTES.slice(k.kind === "fn" ? 0 : 1).map((l) => `w:${l}`);
    const next = kids.find((c) => later.includes(n.name[c] ?? "")) ?? -1;
    const sep = (id: number): string => `<${el(k.note)} ${el("id")}="${id}"/>`;
    before.set(next, `${before.get(next) ?? ""}<${el(pr)}>${sep(-1)}${sep(0)}</${el(pr)}>`);
  }
  if (before.size === 0) return null;
  const splices: XmlSplice[] = [...before].map(([next, text]) => {
    if (next < 0) return appendToRoot(n.t, text);
    const at = n.t.start[next] ?? 0;
    return { from: at, to: at, text };
  });
  return spliceXml(
    n.t.source,
    splices.sort((a, b) => a.from - b.from),
  );
}

/** The style a sheet defines under a built-in name or its usual id, or null. */
function styleNamed(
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
