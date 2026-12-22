// set_ref resolved: the block's cross-references in reading order, the one the op names, and the one place its typed
// words name (ops/ref-named.ts). A reference that shows them already stays, as where the numbers a save changed are the
// ones typed. Its code leads to a bookmark that starts at that place, one of the file's or a new one named by the
// place's anchor, and its switches write the number as it was typed: \w in full, \n alone.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, OpId, SetRef } from "@agentic-office/types";
import { placesNamed, type NamedPlace } from "../ops/ref-named.ts";
import type { Field } from "../ops/ref-written.ts";
import { shown } from "../ops/ref-written.ts";
import { sideNow, writtenAs, type NumberForm, type Target as Marked } from "../ops/ref-shown.ts";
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
import { issue, namedOf } from "./words.ts";

export interface RefPlan {
  readonly k: "ref";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  readonly n: Named;
  readonly field: Field;
  /** What it shows then, its code where that changes, and the bookmark the place lacks; null: it stays as it is. */
  readonly write: {
    readonly text: string;
    readonly code: string | null;
    readonly mark: BookmarkPlan | null;
  } | null;
  /** The save tracks nothing: the field takes its code where it stands. */
  readonly inPlace: boolean;
}

/** The cross-references a line shows among these pieces, in reading order: none a pending deletion takes. */
export function referencesIn(pieces: readonly Piece[]): Field[] {
  return pieces.flatMap((p) => {
    if (p.k === "link") return referencesIn(p.children);
    return p.k === "field" && fieldName(p.instr) === "REF" && !removes(p.revs) ? [p] : [];
  });
}

/** The name of the bookmark a reference is given to the paragraph `anchor` names, where that has none: Word's kind. */
export const refMark = (anchor: AnchorId): string => `_Ref${Number.parseInt(anchor, 36)}`;

const plain = (s: string): string => s.replace(/[\s\u00a0]+/gu, " ").trim().replace(/\.+$/u, "");
const NUMBER = ["\\r", "\\n", "\\w"];
/** The bookmarks Word makes and takes away by itself. */
const PASSING = /^_(?:Toc|GoBack)/u;

/** The code's words with the bookmark `name` and the number switch `how`; null: its bookmark's words. */
function coded(words: readonly string[], name: string, how: string | null): string {
  const rest = words.slice(2).filter((w) => !NUMBER.includes(w.toLowerCase()));
  return ["REF", name, ...(how === null ? [] : [how]), ...rest].join(" ");
}

/** The switch that writes a number in this form: the code's own where it does already. */
function switchFor(own: string | undefined, form: NumberForm, was: NumberForm | null): string {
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

/** Why the words name no one place, or one the reference cannot be led to, and what to write. */
const unnamed = (path: string, typed: string, many: number, now: string): ReturnType<typeof issue> => {
  const number = /\d|^\(\p{L}+\)$/u.test(typed);
  const none = number ? `no clause or heading is numbered ${typed}` : `no heading reads "${typed}"`;
  const some = `${many} clauses or headings are numbered ${typed}`;
  return issue(
    `${path}.shown`,
    many === 0 ? none : many === 1 ? `a simple field (w:fldSimple) cannot be led to ${typed}` : some,
    many === 1
      ? `the number it showed: the reference reads "${now}" still`
      : `the number of one clause or heading, in full: the reference reads "${now}" still`,
  );
};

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
  const fields = referencesIn(para.value.pieces);
  const field = fields[op.ref - 1];
  if (n === undefined || field === undefined)
    return refuse(
      issue(`${path}.ref`, `{${op.anchor}} shows ${fields.length} cross-references`, "one its line shows"),
    );
  const plan = (write: RefPlan["write"], notes: readonly ReceiptNote[] = []): Found<RefPlan> =>
    found({ k: "ref", index, op: id, notes, target, n, field, write, inPlace: !tracked });
  const now = shown(field.result).trim();
  if (plain(now) === plain(op.shown)) return plan(null);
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
  const places = placesNamed(c.state, typed, was?.at ?? null);
  const [place] = places;
  if (place === undefined || places.length > 1)
    return refuse(unnamed(path, typed, places.length, now));
  const old = /^(.*\S)\s+(\S+)$/u.exec(now);
  const wasForm = writtenAs(was?.numbers ?? [], sided ? (old?.[1] ?? "") : now);
  const how = place.form === null ? null : switchFor(NUMBER.find(has), place.form, wasForm);
  const name = markOf(marks, own, place) ?? refMark(place.anchor);
  const code = coded(words, name, how);
  const at = { at: para.value.at, moved: new Set(movedTo(c.state).values()).has(para.value.at) };
  const word = sideNow(old?.[2] ?? "above", { numbers: [], words: null, at: place.para, moved: false }, at);
  const text = sided ? `${typed} ${word ?? side}`.trim() : typed;
  const same = code === coded(words, own, NUMBER.find(has) ?? null);
  if (field.construct === "field.simple" && !same) return refuse(unnamed(path, typed, 1, now));
  const made = marks.has(name)
    ? null
    : bookmarkAround(
        c,
        { op: "add_bookmark", anchor: place.anchor, name, exact: true, ...spanOf(c, place) },
        index,
        id,
      );
  if (made !== null && !made.ok) return made;
  const note: ReceiptNote = {
    note: "ref_led",
    anchor: op.anchor,
    was: now,
    shown: text,
    to: same ? null : place.anchor,
    words: place.text,
  };
  return plan({ text, code: same ? null : code, mark: made?.value ?? null }, [note]);
}

/** The words of the place a new bookmark holds: its number typed there, or all of them. */
function spanOf(c: Context, p: NamedPlace): { readonly expect: string; readonly occurrence: number } {
  if (p.words !== null) return { expect: p.words, occurrence: 1 };
  const at = c.bound.at.get(p.anchor);
  const body = at === undefined ? undefined : c.bound.stories[at.story]?.story.blocks[at.block]?.body;
  return { expect: body?.k === "text" ? body.text : "", occurrence: 1 };
}
