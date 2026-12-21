// Where a copy's comment stands, and where it goes in the file when the merge of its paragraph does not place it: in
// a footnote or an endnote, in a paragraph the copy changed without tracking, or on words of a change that is not
// brought. It goes at the same place of the file's paragraph, else on its words where the file has them once, else on
// the whole paragraph; the receipt says where the words are not the same. A comment with no such place (in a header,
// a text box, a paragraph or a note only the copy has) is named with where it stands.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { attr, children, namedPart, related, type Named } from "../wml/index.ts";
import { inRejected, isDeletion, type Atom } from "./atoms.ts";
import { rejectedKeys, unitsUnder, type Body, type Group, type Unit } from "./blocks.ts";
import { laid } from "./slots.ts";

/** A note's blocks: which list holds it, its part, and its units. */
interface NoteIn {
  readonly kind: "footnotes" | "endnotes";
  readonly part: PartName;
  readonly n: Named;
  readonly units: readonly Unit[];
  readonly text: string;
}

/** The notes of a document but its separators, in the parts' order. */
export function notesOf(doc: OpenDocument, side: string): NoteIn[] {
  const rels = relationshipsOf(doc, mainDocumentPart(doc));
  return (["footnotes", "endnotes"] as const).flatMap((kind) => {
    const part = related(rels, kind);
    const n = namedPart(doc, part);
    if (part === null || n === null) return [];
    return children(n, n.t.root)
      .filter((c) => (attr(n, c, "w", "type") ?? "normal") === "normal")
      .map((c) => {
        const units = unitsUnder(n, c, side);
        return { kind, part, n, units, text: units.map((u) => u.text).join("\n") };
      });
  });
}

type MarkOf = Extract<Atom, { k: "mark" }>;
const isMark = (a: Atom, id: string, kind: MarkOf["kind"]): boolean =>
  a.k === "mark" && a.kind === kind && a.id === id;
const holds = (u: Unit, id: string): boolean =>
  u.group?.atoms.some((a) => isMark(a, id, "ref")) === true;

/** Why a comment has no place in the file. */
export type Placeless = "unmarked" | "header" | "box" | "paragraph" | "note";

/** A paragraph of the file, and the places in it a comment goes between. */
export interface Place {
  readonly part: PartName;
  readonly unit: Unit;
  readonly group: Group;
  /** In a note: its part's elements; null in the body. */
  readonly n: Named | null;
  readonly from: number;
  readonly to: number;
  /** The words it stood on in the copy, and those between the two places in the file. */
  readonly on: string;
  readonly now: string;
}

/** The kinds of a comment's marks a document's parts hold, and the part of its reference. */
export interface Marked {
  readonly kinds: ReadonlySet<MarkOf["kind"]>;
  readonly part: PartName | null;
}

const KINDS: Readonly<Record<string, MarkOf["kind"]>> = {
  "w:commentRangeStart": "start",
  "w:commentRangeEnd": "end",
  "w:commentReference": "ref",
};

/** Every comment's marks, by its id, in the parts given. */
export function marksIn(stories: readonly { part: PartName; named: Named }[]): Map<string, Marked> {
  const out = new Map<string, { kinds: Set<MarkOf["kind"]>; part: PartName | null }>();
  for (const { part, named: n } of stories)
    for (let i = 0; i < n.t.count; i++) {
      const kind = KINDS[n.name[i] ?? ""];
      if (kind === undefined) continue;
      const id = attr(n, i, "w", "id") ?? "";
      const at = out.get(id) ?? { kinds: new Set(), part: null };
      at.kinds.add(kind);
      if (kind === "ref") at.part = part;
      out.set(id, at);
    }
  return out;
}

const words = (atoms: readonly Atom[]): string =>
  atoms.map((a) => (a.k === "char" && !a.code ? a.ch : "")).join("");

/** Where the comment's range and reference stand among a paragraph's rejected-view characters, and its words. */
function spanIn(g: Group, id: string): { from: number; to: number; on: string } {
  const at = (kind: MarkOf["kind"]): number => g.atoms.findIndex((a) => isMark(a, id, kind));
  const [start, end, ref] = [at("start"), at("end"), at("ref")];
  const count = (k: number): number => g.atoms.slice(0, k).filter(inRejected).length;
  // Without its start or end here the range reaches in from, or out to, another paragraph.
  const last = end < 0 ? ref : end;
  const first = start >= 0 ? start : end < 0 ? ref : 0;
  const inside = g.atoms.slice(first, last).filter((a) => !a.chain.some(isDeletion));
  return { from: count(first), to: count(last), on: words(inside) };
}

/** The two paragraphs' characters alike at the start, and at the end. */
function alike(a: readonly string[], b: readonly string[]): { head: number; tail: number } {
  const most = Math.min(a.length, b.length);
  let head = 0;
  while (head < most && a[head] === b[head]) head++;
  let tail = 0;
  while (tail < most - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++;
  return { head, tail };
}

/** The places in the file's paragraph for a comment that stands so in the copy's. */
function placed(file: Group, copy: Group, id: string): Pick<Place, "from" | "to" | "on" | "now"> {
  const s = spanIn(copy, id);
  const mine = rejectedKeys(file.atoms);
  const theirs = rejectedKeys(copy.atoms);
  const { head, tail } = alike(mine, theirs);
  const there = (p: number): number | null =>
    p <= head ? p : theirs.length - p <= tail ? mine.length - (theirs.length - p) : null;
  const [from, to] = [there(s.from), there(s.to)];
  const r = laid(file.atoms).r;
  const at = (a: number, b: number) => ({ from: a, to: b, on: s.on, now: words(r.slice(a, b)) });
  if (from !== null && to !== null && from <= to) return at(from, to);
  const text = words(r);
  const once = s.on === "" ? -1 : text.indexOf(s.on);
  if (once < 0 || text.indexOf(s.on, once + 1) >= 0) return at(0, r.length);
  const chars = r.flatMap((a, k) => (a.k === "char" && !a.code ? [k] : []));
  return at(chars[once] ?? 0, (chars[once + s.on.length - 1] ?? 0) + 1);
}

/** What finding a copy's comments their places reads: both bodies and notes, and the paragraphs paired. */
export interface Sides {
  readonly file: Body;
  readonly fileNotes: readonly NoteIn[];
  readonly copy: Body;
  readonly copyNotes: readonly NoteIn[];
  /** The copy's unit index to the file's. */
  readonly back: ReadonlyMap<number, number>;
}

/** The file's note for the copy's: the one with its words, the same one of several, else the one in its place. */
function noteFor(s: Sides, k: number): NoteIn | undefined {
  const note = s.copyNotes[k] as NoteIn;
  const same = (x: NoteIn): boolean => x.kind === note.kind && x.text === note.text;
  const nth = s.copyNotes.slice(0, k).filter(same).length;
  const alikeOnes = s.fileNotes.filter(same);
  if (alikeOnes.length > 0) return alikeOnes[nth];
  const here = s.fileNotes[k];
  return s.fileNotes.length === s.copyNotes.length && here?.kind === note.kind ? here : undefined;
}

/** Where a comment of the copy goes in the file, or why it has no place there. */
export function placeOf(s: Sides, id: string, marked: Marked | undefined): Place | Placeless {
  if (marked === undefined || marked.part === null) return "unmarked";
  const to = (part: PartName, n: Named | null, unit: Unit | undefined, from: Unit): Place | null =>
    unit?.group == null || from.group === null
      ? null
      : { part, unit, group: unit.group, n, ...placed(unit.group, from.group, id) };
  if (marked.part === s.copy.part) {
    const unit = s.copy.units.find((u) => holds(u, id));
    if (unit === undefined) return "box";
    return to(s.file.part, null, s.file.units[s.back.get(unit.index) ?? -1], unit) ?? "paragraph";
  }
  const k = s.copyNotes.findIndex((x) => x.units.some((u) => holds(u, id)));
  const from = s.copyNotes[k]?.units.find((u) => holds(u, id));
  if (from === undefined)
    return s.copyNotes.some((x) => x.part === marked.part) ? "box" : "header";
  const note = noteFor(s, k);
  return (note && to(note.part, note.n, note.units[from.index], from)) ?? "note";
}
