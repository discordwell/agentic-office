// set_ref resolved: the block's cross-references in reading order, the one the op names, and the one place its typed
// words name (ops/ref-named.ts). A reference that shows them already stays, as where the numbers a save changed are the
// ones typed. Its code leads to a bookmark that starts at that place, one of the file's or a new one named by the
// place's anchor, and its switches write the number as it was typed: \w in full, \n alone.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, OpId, SetRef } from "@agentic-office/types";
import { placesNamed, type NamedPlace } from "../ops/ref-named.ts";
import type { Field } from "../ops/ref-written.ts";
import { shown } from "../ops/ref-written.ts";
import { sideNow, signsApart, writtenAs, type NumberForm, type Target as Marked } from "../ops/ref-shown.ts";
import { movedTo, targets } from "../ops/refs.ts";
import {
  found,
  locateTarget,
  refuse,
  textParagraph,
  type Context,
  type Found,
  type Target,
} from "../ops/targets.ts";
import { removes } from "../revisions/read/shape.ts";
import { fieldName, type Named, type Piece } from "../wml/index.ts";
import { bookmarkAround, type BookmarkPlan } from "./bookmarks.ts";
import { issue, namedOf, type Words } from "./words.ts";

export interface RefPlan {
  readonly k: "ref";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  readonly n: Named;
  /** The reference led elsewhere, or the words that become one (reference-words.ts). */
  readonly field: Field | Words;
  /** What it shows then, its code where that changes, and the bookmark the place lacks; null: it stays as it is. */
  readonly write: {
    readonly text: string;
    readonly code: string | null;
    readonly mark: BookmarkPlan | null;
  } | null;
  /** The save tracks nothing: the field takes its code where it stands. */
  readonly inPlace: boolean;
}

/** The fields of `name` a line shows among these pieces, in reading order: none a pending deletion takes. */
export function referencesIn(pieces: readonly Piece[], name: "REF" | "PAGEREF" = "REF"): Field[] {
  return pieces.flatMap((p) => {
    if (p.k === "link") return referencesIn(p.children, name);
    return p.k === "field" && fieldName(p.instr) === name && !removes(p.revs) ? [p] : [];
  });
}

/** The name of the bookmark a reference is given to the paragraph `anchor` names, where that has none: Word's kind. */
export const refMark = (anchor: AnchorId): string => `_Ref${Number.parseInt(anchor, 36)}`;

export const plain = (s: string): string => signsApart(s).words.replace(/[\s\u00a0]+/gu, " ").trim().replace(/\.+$/u, "");
export const NUMBER: readonly string[] = ["\\r", "\\n", "\\w"];
/** The bookmarks Word makes and takes away by itself. */
const PASSING = /^_(?:Toc|GoBack)/u;

/** A code's words with the bookmark `name` and the number switch `how`; null: its bookmark's words. */
export function coded(words: readonly string[], name: string, how: string | null): string {
  const rest = words.slice(2).filter((w) => !NUMBER.includes(w.toLowerCase()));
  return ["REF", name, ...(how === null ? [] : [how]), ...rest].join(" ");
}

/** The switch that writes a number in this form: the code's own where it does already. */
export function switchFor(own: string | undefined, form: NumberForm, was: NumberForm | null): string {
  if (form.plain) return own ?? "\\r";
  // \r leaves out the levels the reference's own clause has, so it writes both forms: it stays where it wrote this one.
  if (own === "\\r" && was !== null && !was.plain && was.alone === form.alone) return own;
  return form.alone ? "\\n" : "\\w";
}

/** The bookmark of the file that a reference to `p` leads to, the one it has now first. */
function markOf(marks: ReadonlyMap<string, Marked>, own: string, p: NamedPlace): string | null {
  const fits = ([name, t]: readonly [string, Marked]): boolean =>
    t.at === p.para && !t.moved && !PASSING.test(name) && (p.words === null || t.words?.trim() === p.words.trim());
  const all = [...marks].filter(fits).map(([name]) => name);
  return all.find((x) => x === own) ?? all.find((x) => x.startsWith("_Ref")) ?? all[0] ?? null;
}

/** Why the words name no one place, or one that no reference can lead to from there, and what to write. */
export function unnamed(
  path: string,
  typed: string,
  why: number | string,
  stands: string,
): ReturnType<typeof issue> {
  const number = /\d|^\(\p{L}+\)$/u.test(typed);
  const none = number ? `no clause or heading is numbered ${typed}` : `no heading reads "${typed}"`;
  const some = `${why} clauses or headings are numbered ${typed}`;
  return typeof why === "string"
    ? issue(`${path}.shown`, why, `plain words there: ${stands}`)
    : issue(
        `${path}.shown`,
        why === 0 ? none : some,
        `the number of one clause or heading, in full: ${stands}`,
      );
}

export function resolveRef(
  c: Context,
  op: SetRef,
  index: number,
  id: OpId,
  tracked: boolean,
): Found<RefPlan> {
  const path = `ops[${index}]`;
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const target = located.value;
  const para = textParagraph(c, target);
  if (!para.ok) return para;
  const n = namedOf(c, target);
  const fields = referencesIn(para.value.pieces, op.page === true ? "PAGEREF" : "REF");
  const field = fields[(op.ref ?? 0) - 1];
  if (n === undefined || field === undefined)
    return refuse(
      issue(`${path}.ref`, `{${op.anchor}} shows ${fields.length} cross-references`, "one its line shows"),
    );
  const plan = (write: RefPlan["write"], notes: readonly ReceiptNote[] = []): Found<RefPlan> =>
    found({ k: "ref", index, op: id, notes, target, n, field, write, inPlace: !tracked });
  const { lead: before, words: now, tail } = signsApart(shown(field.result));
  if (plain(now) === plain(op.shown)) return plan(null);
  const kept = { note: "ref_led", anchor: op.anchor, was: now, shown: op.shown, to: null, words: "" } as const;
  // Word works out page numbers when it lays the pages out: the field shows the one typed until then.
  if (op.page === true) return plan({ text: `${before}${signsApart(op.shown).words}${tail}`, code: null, mark: null }, [kept]);
  const words = field.instr.match(/"[^"]*"|[^\s"]+/gu) ?? [];
  const own = (words[1] ?? "").replace(/^"|"$/gu, "");
  const has = (s: string): boolean => words.some((w) => w.toLowerCase() === s);
  // \p: the word for where the place stands, "5 above".
  const sided = has("\\p") && NUMBER.some(has);
  const [, typed = plain(op.shown), side = ""] = sided
    ? (/^(.*\S)\s+(\p{L}+)$/u.exec(plain(op.shown)) ?? [])
    : [];
  const marks = targets(c.state);
  const was = marks.get(own);
  const places = placesNamed(c.state, typed, { led: was?.at });
  const [place] = places;
  const stands = `the reference reads "${now}" still`;
  if (place === undefined || places.length > 1)
    return refuse(unnamed(path, typed, places.length, stands));
  const old = /^(.*\S)\s+(\S+)$/u.exec(now);
  const wasForm = writtenAs(was?.numbers ?? [], sided ? (old?.[1] ?? "") : now);
  const how = place.form === null ? null : switchFor(NUMBER.find(has), place.form, wasForm);
  const lead = leadTo(c, place, marks, own, index, id);
  if (!lead.ok) return lead;
  const { name, mark } = lead.value;
  const code = coded(words, name, how);
  const at = { at: para.value.at, moved: new Set(movedTo(c.state).values()).has(para.value.at) };
  const word = sideNow(old?.[2] ?? "above", { numbers: [], words: null, at: place.para, moved: false }, at);
  const text = sided ? `${typed} ${word ?? side}`.trim() : typed;
  const same = code === coded(words, own, NUMBER.find(has) ?? null);
  if (field.construct === "field.simple" && !same) {
    const why = `a simple field (w:fldSimple) cannot be led to ${typed}`;
    return refuse(unnamed(path, typed, why, stands));
  }
  const note: ReceiptNote = { ...kept, shown: text, to: same ? null : place.anchor, words: place.text };
  return plan({ text: `${before}${text}${tail}`, code: same ? null : code, mark }, [note]);
}

/** The bookmark that leads to a place: one that starts there, the one of now first, or a new one round its words. */
export function leadTo(
  c: Context,
  place: NamedPlace,
  marks: ReadonlyMap<string, Marked>,
  own: string,
  index: number,
  id: OpId,
): Found<{ readonly name: string; readonly mark: BookmarkPlan | null }> {
  const name = markOf(marks, own, place) ?? refMark(place.anchor);
  if (marks.has(name)) return found({ name, mark: null });
  const at = c.bound.at.get(place.anchor);
  const body = at === undefined ? undefined : c.bound.stories[at.story]?.story.blocks[at.block]?.body;
  // Its number typed there, or all its words.
  const expect = place.held ?? place.words ?? (body?.k === "text" ? body.text : "");
  const span = { anchor: place.anchor, expect, occurrence: 1, exact: true } as const;
  const made = bookmarkAround(c, { op: "add_bookmark", name, ...span }, index, id);
  return made.ok ? found({ name, mark: made.value }) : made;
}
