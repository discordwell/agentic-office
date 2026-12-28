// Lists written in body.md: "- " makes a bulleted item and "1. " a numbered one. A number or a bullet the agent typed
// at the start of a line that becomes a real list item is dropped, since the document numbers the item, and the save
// says so (label_dropped); a number typed in a form of its own, a) or (i), numbers its list in that form. A number typed
// on a bulleted item, or a bullet on a numbered one, takes the item to a list of that kind (relist.ts has the other
// ways to write it). A plain line
// whose base starts with a typed number keeps the one it is written with as words: the document numbers by hand there.
import type { InlineToken } from "@agentic-office/contracts";
import { typedNumbers } from "../../../core/styles/typed-numbers.ts";
import { tagOf } from "./block.ts";
import type { BlockLine } from "./line.ts";
import { isOwn, type Entry, type Seq, type Sink } from "./seq.ts";

export type ListKind = "bullet" | "number";

/** A typed number or bullet at a text's start, before a space: "1.", "(c)", "iv)", "B.", "•", "–", "-". */
const LABEL = /^(?:\(?([0-9]{1,3}|[A-Za-z]|[ivxIVX]{2,4})[.)]|([•·◦▪–-]))(?= |$)/u;
/** "1. " written as a line's marker, two spaces before it per level below the first: a numbered item. */
const NUMBERED = /^((?: {2})*)[0-9]{1,3}[.)] /u;
/** A heading's tag: a line so tagged is a heading as one written "# " is, and a number it starts with is its words. */
const HEADING_TAG = /^Heading [1-9]$/u;

/** Whether a line's [ ] names a heading style, whose typed number numbers its section by hand. */
export const headingTagged = (line: { readonly meta: readonly string[] }): boolean =>
  line.meta.some((m) => HEADING_TAG.test(m));

/** Word's own list styles, List Bullet and List Number 2: the kind each names, and the level it numbers. */
export const LIST_TAG: RegExp = /^list (bullet|number)(?: ([2-5]))?$/iu;

/** The kind of list a line's [ ] asks for by naming a List Bullet or List Number style; null for none. */
export function tagKind(tag: string | null): ListKind | null {
  const m = tag === null ? null : LIST_TAG.exec(tag);
  return m === null ? null : m[1]?.toLowerCase() === "number" ? "number" : "bullet";
}

/** A list's kind as its computed label shows it, a lone "o" being Word's bullet one level in; null for no label. */
export function kindOfLabel(label: string | null): ListKind | null {
  if (label === null || label.trim() === "") return null;
  if (label === "o") return "bullet";
  return /[\p{L}\p{N}]/u.test(label) ? "number" : "bullet";
}

/**
 * A typed label taken off the start of a line's text: the label's kind, and the text after it, with the space or the
 * one tab that followed it. null when the text starts with none, or with a number typed as signs, "2\. Deliveries".
 */
export function withoutTypedLabel(
  text: readonly InlineToken[],
): { readonly kind: ListKind; readonly text: InlineToken[]; readonly label: string } | null {
  const [first] = text;
  if (first?.t !== "text" || first.signs === true) return null;
  const m = LABEL.exec(first.text);
  if (m === null) return null;
  const rest = text.slice(1);
  const after = first.text.slice(m[0].length);
  const [kind, label]: [ListKind, string] = [m[2] === undefined ? "number" : "bullet", m[0]];
  if (after === "" && rest[0]?.t === "tab") return { kind, label, text: rest.slice(1) };
  if (!after.startsWith(" ")) return after === "" ? { kind, label, text: rest } : null;
  const left = after.replace(/^ +/u, "");
  return { kind, label, text: left === "" ? rest : [{ ...first, text: left }, ...rest] };
}

/**
 * The form a new numbered list takes from the number typed on its first item, "a)", "(i)" or "3.", for set_list's
 * `numbers`, which also sets its first number; undefined for "1.", the folder's own way to write a numbered item, which
 * keeps the document's numbers.
 */
export const typedForm = (label: string): string | undefined =>
  label === "1." ? undefined : label;

/**
 * The forms a number shows, as its format and the signs around it: "a)" is a letter in "%)". A lone letter that is
 * also a roman numeral ("i)", "v.") reads both ways, so the ninth item of a list lettered a) still matches it.
 */
function formsOf(label: string | null): string[] {
  const t = label === null ? null : typedNumbers(label);
  if (t === null) return [];
  const roman = /^\(?[ivxlcdm][.)]$/iu.test(label ?? "") && t.fmt.endsWith("Roman");
  const letter = t.fmt === "lowerRoman" ? "lowerLetter" : "upperLetter";
  return [`${t.fmt} ${t.text}`, ...(roman ? [`${letter} ${t.text}`] : [])];
}

/** Whether a typed number is in the form a list's own number shows: a) after a), not a) after 1. */
export const sameForm = (typed: string, label: string | null): boolean =>
  formsOf(typed).some((f) => formsOf(label).includes(f));

/** The text a line's base starts with, as typed: what a line that keeps its typed number still starts with. */
const startOf = (text: readonly InlineToken[]): string =>
  text[0]?.t === "text" ? text[0].text : "";

/** A line's words without the spaces before them. */
export function unspaced(text: readonly InlineToken[]): InlineToken[] {
  const [first, ...rest] = text;
  return first?.t === "text" ? [{ ...first, text: first.text.replace(/^ +/u, "") }, ...rest] : [...text];
}

/**
 * A plain line written with "1. " before its text, two spaces before it per level below the first, as a numbered item
 * at that level with the number taken off, or null. `base`: the line's base; one that starts with a typed number is
 * numbered by hand, so a number there is words. A heading, by its "# " or its tag, numbers its section by hand.
 */
export function numberedLine(line: BlockLine, base: BlockLine | null): BlockLine | null {
  if (line.marker !== null || line.label !== null) return null;
  if (headingTagged(line)) return null;
  const start = startOf(line.text);
  const m = NUMBERED.exec(start);
  if (m === null) return null;
  if (base !== null && base.marker === null && NUMBERED.test(startOf(base.text))) return null;
  const typed = withoutTypedLabel(unspaced(line.text));
  if (typed === null) return null;
  return { ...line, marker: { m: "item", level: (m[1]?.length ?? 0) / 2 + 1 }, text: typed.text };
}

/**
 * A number or bullet typed in place of an item's shown number ⟨1.⟩, which the base's words do not start with: the agent
 * numbered the item, so it is no part of the words. After a kept ⟨1.⟩, "E. coli" or "(b) The" are words.
 */
function retyped(line: BlockLine, base: BlockLine): ReturnType<typeof withoutTypedLabel> {
  if (line.label !== null || base.label === null) return null;
  const typed = withoutTypedLabel(line.text);
  return typed === null || startOf(base.text).startsWith(typed.label) ? null : typed;
}

/** The label the item a line stands for shows, null for a line that is no item of the document. */
export function shownLabel(e: Entry | undefined): string | null {
  const b = e?.base?.block;
  return b !== undefined && "list" in b ? (b.list?.label ?? null) : null;
}

/** Whether `kind` is another than that of the list an item of the document is in: it leaves that list for one of it. */
export const turns = (e: Entry, kind: ListKind): boolean => {
  const own = kindOfLabel(shownLabel(e));
  return own !== null && own !== kind;
};

/** One letter and a dot, "J." or "e.": minutes and notes write it before a name or a word ("J. Patel", "E. coli"). */
export const LETTER_DOT: RegExp = /^[A-Za-z]\.$/u;
const ROMAN: Readonly<Record<string, number>> = {
  i: 1,
  v: 5,
  x: 10,
  l: 50,
  c: 100,
  d: 500,
  m: 1000,
};

/** A label's readings as a number, its form and value: "b." is letter 2; "v." is letter 22 or roman 5. */
function readings(label: string | null): { readonly form: string; readonly value: number }[] {
  const t = label === null ? null : typedNumbers(label);
  if (t === null) return [];
  const one = /^\(?([A-Za-z])[.)]$/u.exec(label ?? "")?.[1];
  if (one === undefined) return [{ form: `${t.fmt} ${t.text}`, value: t.start }];
  const [low, upper] = [one.toLowerCase(), one !== one.toLowerCase()];
  const letter = {
    form: `${upper ? "upper" : "lower"}Letter ${t.text}`,
    value: low.charCodeAt(0) - 0x60,
  };
  const roman = ROMAN[low];
  return roman === undefined
    ? [letter]
    : [letter, { form: `${upper ? "upper" : "lower"}Roman ${t.text}`, value: roman }];
}

/** Whether the number `next` goes on by one from `prev` in its form: 2. after 1., b) after a), ii. after i. */
export const followsOn = (prev: string | null, next: string): boolean =>
  readings(next).some((n) =>
    readings(prev).some((p) => p.form === n.form && p.value + 1 === n.value),
  );

/** Whether a typed number is the first of the form a list's own number shows: (a) beside (c), i. beside ii. */
export const opensAs = (typed: string, label: string | null): boolean =>
  readings(typed).some((n) => n.value === 1 && readings(label).some((p) => p.form === n.form));

/** Whether "3." goes on after a clause's own number, "Clause 2:", which no list a line can type is numbered as. */
export function carriesOn(prev: string | null, next: string): boolean {
  if (prev === null || typedNumbers(prev) !== null) return false;
  const [last, own] = [/^[^0-9]+([0-9]+)[^0-9\p{L}]*$/u.exec(prev)?.[1], /^([0-9]+)\.$/u.exec(next)?.[1]];
  return last !== undefined && own !== undefined && Number(last) + 1 === Number(own);
}

/** An item line's level and label: the one typed on it when it is read (`typed`), else the one it shows. */
interface Mark {
  readonly level: number;
  readonly label: string | null;
  readonly typed: boolean;
}

/**
 * Whether the item line `k`'s typed label numbers it: a run of two or more item lines of its level, deeper items
 * passed over, whose labels go on by one in one form, from the form's first (a., b.) or with an item the document has
 * (a line after ⟨B.⟩ typed C.). A lone "J." before words is words.
 */
function inRun(marks: readonly (Mark | null)[], k: number): boolean {
  const at = marks[k];
  if (at === null || at === undefined) return false;
  return readings(at.label).some(({ form, value }) => {
    let [length, first, held] = [1, value, false];
    for (const dir of [-1, 1]) {
      let want = value;
      for (let j = k + dir; ; j += dir) {
        const m = marks[j];
        if (m === null || m === undefined || m.level < at.level) break;
        if (m.level > at.level) continue;
        want += dir;
        if (!readings(m.label).some((r) => r.form === form && r.value === want)) break;
        length++;
        first = Math.min(first, want);
        held ||= !m.typed;
      }
    }
    return length > 1 && (first === 1 || held);
  });
}

/** The typed label a line that becomes an item, or one typed in place of an item's ⟨1.⟩, is read with. */
function typedOn(e: Entry): ReturnType<typeof withoutTypedLabel> {
  if (e.line.kind !== "block" || e.line.marker?.m !== "item") return null;
  const base = e.base?.line.kind === "block" ? e.base.line : null;
  const becomes = base === null || base.marker?.m !== "item";
  return becomes ? withoutTypedLabel(e.line.text) : retyped(e.line, base);
}

function markOf(e: Entry): Mark | null {
  if (e.line.kind !== "block" || e.refused || e.line.marker?.m !== "item") return null;
  if (e.outline !== undefined) return null;
  const typed = typedOn(e);
  return {
    level: e.line.marker.level,
    label: typed?.label ?? shownLabel(e),
    typed: typed !== null,
  };
}

/** A new line's words without the spaces before them, which name no level after a marker, or where no number follows them. */
function unindented(line: BlockLine): BlockLine {
  if (line.anchor !== "new") return line;
  const [first, ...rest] = line.text;
  if (first?.t !== "text") return line;
  const left = first.text.replace(/^ +/u, "");
  if (left === first.text) return line;
  return { ...line, text: left === "" ? rest : [{ ...first, text: left }, ...rest] };
}

/**
 * Whether the new item line `k` shows a number, "- ⟨1.⟩ …", in a run of item lines none of which the document numbers:
 * it asks for a numbered list, where beside a numbered item it is one more of that list whatever it shows.
 */
function numberedAlone(entries: readonly Entry[], k: number): boolean {
  const item = (e: Entry | undefined): boolean =>
    e?.line.kind === "block" && e.line.marker?.m === "item";
  const line = entries[k]?.line;
  if (line?.kind !== "block" || kindOfLabel(line.label) !== "number") return false;
  for (const step of [-1, 1])
    for (let j = k + step; item(entries[j]); j += step)
      if (kindOfLabel(shownLabel(entries[j] as Entry)) === "number") return false;
  return true;
}

/**
 * Each line that becomes a list item, read as one: "1. " before a plain line's text makes it a numbered item, and a
 * typed number or bullet after "- " goes, since the document numbers the item. A number typed in place of an item's
 * ⟨1.⟩ goes too; typed in another form (a) for 1.), the item and those typed after it start a list in that form
 * (`reform`), as a new line typed so does; so do those typed with a number on a bulleted item, or with a bullet on a
 * numbered one. A lone letter and dot is words but in a run (inRun). Each is noted. A new
 * line's spaces before its words are none of them (unindented), but where the lines are taken as given (`asGiven`).
 */
export function readLists(seq: Seq, out: Sink, asGiven = false): void {
  if (!asGiven)
    for (const e of seq.entries) if (e.line.kind === "block" && e.line.marker !== null) e.line = unindented(e.line);
  // Read once a letter and dot asks what stands beside it, as the lines are before any is read.
  const marks = seq.entries.some((e) => !isOwn(e) && LETTER_DOT.test(typedOn(e)?.label ?? "")) ? seq.entries.map(markOf) : [];
  for (const [k, e] of seq.entries.entries()) {
    if (isOwn(e)) {
      if (e.line.kind === "block" && e.line.marker?.m === "item" && !e.refused && e.outline === undefined) e.kind = kindOfLabel(shownLabel(e)) ?? "bullet";
      continue;
    }
    // A line an outline numbers was read already (outline.ts).
    if (e.line.kind !== "block" || e.refused || e.outline !== undefined) continue;
    const base = e.base?.line.kind === "block" ? e.base.line : null;
    const numbered = base?.marker?.m === "item" ? null : numberedLine(e.line, base);
    if (numbered !== null) {
      const typed = withoutTypedLabel(unspaced(e.line.text));
      e.line = numbered;
      e.kind = "number";
      // One level in, the list's own form numbers the line: "1. " there asks for none, as Word letters that level.
      const top = numbered.marker?.m === "item" && numbered.marker.level === 1;
      e.numbers = typed === null || !top ? undefined : typedForm(typed.label);
      if (typed !== null) e.typed = typed.label;
      out.notes.push({ note: "label_dropped", at: e.line.at });
      continue;
    }
    if (e.line.marker?.m !== "item") {
      if (!asGiven) e.line = unindented(e.line);
      continue;
    }
    // An item keeps its list's kind wherever its line goes; any other "- " line is bulleted.
    const own = shownLabel(e);
    const becomes = base === null || base.marker?.m !== "item";
    const asked =
      becomes && e.from === undefined
        ? (tagKind(tagOf(e.line.meta)) ?? (numberedAlone(seq.entries, k) ? "number" : null))
        : null;
    e.kind = asked ?? kindOfLabel(own) ?? "bullet";
    if (asked === "bullet") e.bullet = true;
    const typed = typedOn(e);
    if (typed === null || (LETTER_DOT.test(typed.label) && !inRun(marks, k))) continue;
    e.line = { ...e.line, text: typed.text };
    out.notes.push({ note: "label_dropped", at: e.line.at });
    const turned = !becomes && turns(e, typed.kind);
    if (typed.kind === "number") e.typed = typed.label;
    else if (becomes || turned) e.bullet = true;
    const form = typed.kind === "number" ? typedForm(typed.label) : undefined;
    if (!becomes && !turned && (form === undefined || sameForm(form, own))) continue;
    e.kind = typed.kind;
    if (form !== undefined) e.numbers = form;
    if (!becomes) e.reform = true;
  }
}
