// A new line numbered by hand between a list's items, as "47A. Words" or "- 47A Words" after the item ⟨47.⟩: the number
// of the item above it with a letter, which no list counts to. It stands in the list as a line typed there in Word
// does, copied from that item with no number of its own, its typed one before a tab and the list's indent its own, so
// the items after it keep their numbers. "47B." goes on from a line "47A." the document has or the save adds.
import type { InlineToken } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { tagOf } from "./block.ts";
import { LIKE } from "./faces.ts";
import { beside, isItemLine, levelOf } from "./item-lines.ts";
import { numberOf } from "./list-plan.ts";
import type { BlockLine } from "./line.ts";
import type { Entry, Seq } from "./seq.ts";

/** A line's first word as a number with a letter after it, and its words after that. */
interface Lettered {
  readonly word: string;
  /** The number less its signs, "47" or "2.3", and its letters. */
  readonly number: string;
  readonly letters: string;
  readonly signed: boolean;
  readonly rest: InlineToken[];
}

const WORD = /^\(?(\S*[0-9])([A-Z]{1,2}|[a-z])([.)]{0,2})$/u;
/** A list's number less the signs around it. */
const numberIn = (label: string | null): string | null =>
  label === null ? null : (/^\(?(\S*[0-9])[.)]{0,2}$/u.exec(label)?.[1] ?? null);

function letteredIn(text: readonly InlineToken[]): Lettered | null {
  const [first, ...rest] = text;
  if (first?.t !== "text" || first.signs === true) return null;
  const word = /^\S+/u.exec(first.text)?.[0] ?? "";
  const m = WORD.exec(word);
  const after = first.text.slice(word.length);
  if (m === null || (after === "" && rest[0]?.t !== "tab")) return null;
  const words = after.trimStart();
  const left = words === "" ? rest : [{ ...first, text: words }, ...rest];
  return {
    word,
    number: m[1] ?? "",
    letters: m[2] ?? "",
    signed: m[3] !== "",
    rest: left[0]?.t === "tab" ? left.slice(1) : left,
  };
}

/** Whether `letters` are the next after `before`'s, null for none: A, then B. */
function inOrder(before: string | null, letters: string): boolean {
  if (before === null) return letters.toLowerCase() === "a";
  return (
    letters.length === before.length &&
    letters.slice(0, -1) === before.slice(0, -1) &&
    letters.charCodeAt(letters.length - 1) === before.charCodeAt(before.length - 1) + 1
  );
}

const lineOf = (e: Entry | undefined): BlockLine | null =>
  e?.line.kind === "block" && !e.refused ? e.line : null;

/** Whether entry `e` is a plain paragraph, as one that goes on with the item above it. */
function isPlain(e: Entry | undefined): boolean {
  const line = lineOf(e);
  return line !== null && line.marker === null && line.text.length > 0;
}

/** The item line that shows `number` in the run of item lines above entry `k`, plain lines between; null for none. */
function itemOf(seq: Seq, k: number, number: string): number | null {
  const over = (j: number): number => beside(seq.entries, j, -1);
  let j = over(k);
  while (isPlain(seq.entries[j])) j = over(j);
  for (; isItemLine(seq.entries[j]); j = over(j))
    if (numberIn(numberOf(seq.entries[j], false)) === number) return j;
  return null;
}

/** A line the document has, just above, that is itself numbered by hand so: the new one is like it. */
function handAbove(above: Entry | undefined, l: Lettered): AnchorId | null {
  const line = above?.base === null ? null : lineOf(above);
  const had = line === null || line.marker !== null ? null : letteredIn(line.text);
  const goesOn = had !== null && had.number === l.number && inOrder(had.letters, l.letters);
  return goesOn ? (above?.base?.anchor ?? null) : null;
}

const TAB: InlineToken = { t: "tab" };
const typedAs = (l: Lettered): InlineToken[] => [
  { t: "text", text: l.word, marks: [] },
  TAB,
  ...l.rest,
];

function read(seq: Seq, k: number, e: Entry): boolean {
  const line = lineOf(e);
  const fresh = e.base === null && e.from === undefined && e.outline === undefined;
  if (!fresh || line === null || line.marker?.m === "heading" || line.label !== null) return false;
  if (tagOf(line.meta) !== null || line.meta.some((m) => LIKE.test(m))) return false;
  const l = letteredIn(line.text);
  if (l === null) return false;
  const above = seq.entries[k - 1];
  const hand = line.marker === null ? handAbove(above, l) : null;
  if (hand !== null) {
    e.line = { ...line, meta: [...line.meta, `like {${hand}}`], text: typedAs(l) };
    return true;
  }
  const j = itemOf(seq, k, l.number);
  const item = j === null ? undefined : seq.entries[j];
  const level = levelOf(item);
  if (j === null || (line.marker !== null && line.marker.level !== level)) return false;
  const before = above?.lettered?.after === j ? above.lettered.letters : null;
  const upper = /^[A-Z]/u.test(l.letters);
  if (!inOrder(before, l.letters) && !(l.signed && upper)) return false;
  e.line = { ...line, marker: { m: "item", level }, text: typedAs(l) };
  e.kind = "number";
  e.typed = numberOf(item, false) ?? "";
  e.lettered = { after: j, letters: l.letters };
  return true;
}

/** Each new line of the body numbered so, read as one (Entry.lettered); its words as saved go into `lines`, by "file:line". */
export function readLettered(seq: Seq, lines: Map<string, readonly InlineToken[]>): void {
  if (seq.group !== "body") return;
  for (const [k, e] of seq.entries.entries())
    if (e.base === null && read(seq, k, e) && e.line.kind === "block")
      lines.set(`${e.line.at.file}:${e.line.at.line}`, e.line.text);
}
