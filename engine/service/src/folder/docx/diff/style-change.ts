// What a changed style line asks of its style (diff/styles.ts): the set_paragraph that takes it there, field by field,
// its own languages one of each kind, and a lang word that names no language tag refused with the form it takes.
import { langForm, SCRIPTS, unreadLangWord, type Script } from "@agentic-office/contracts/marks";
import { LANGUAGE_TAGS, type AnchorId, type SetParagraph } from "@agentic-office/types";
import { languageSlot, type LanguageSlot } from "../../../core/styles/slots.ts";
import { faceOf, marksIn } from "./style-face.ts";
import { LIST_ITEM, type Row } from "./styles.ts";

type Op = { -readonly [K in keyof SetParagraph]: SetParagraph[K] };

/** The typeface a line gives letters of a script: the one it names for them, else the one it names for all. */
const fontFor = (r: Row, s: Script): string | undefined => r.fonts[s] ?? r.face?.font ?? undefined;

/** The fonts that take a style from `was` to `now` into `op`; false where `now` leaves out one that `was` names. */
function fontsChange(was: Row, now: Row, op: Partial<Op>): boolean {
  const all = now.face?.font ?? null;
  if (Object.keys(was.fonts).length + Object.keys(now.fonts).length === 0) {
    if (all !== null && all !== was.face?.font) op.font = all;
    // A size or a mark typed with no font keeps the one the style has, as a style has one.
    return all !== null || now.face !== null || (was.face?.font ?? null) === null;
  }
  if (SCRIPTS.some((s) => was.fonts[s] !== undefined && fontFor(now, s) === undefined)) return false;
  const turned = SCRIPTS.filter((s) => fontFor(now, s) !== undefined && fontFor(now, s) !== fontFor(was, s));
  if (all !== null && turned.some((s) => now.fonts[s] === undefined)) op.font = all;
  const own = SCRIPTS.filter((s) => now.fonts[s] !== undefined && (op.font !== undefined || turned.includes(s)));
  if (own.length > 0) op.fonts = Object.fromEntries(own.map((s) => [s, now.fonts[s]]));
  return true;
}

/** The face fields that take a style from `was` to `now` into `op`; false when a change is not one a save writes. */
export function faceChange(was: Row, now: Row, op: Partial<Op> = {}): boolean {
  if (now.ink !== was.ink) op.color = now.ink ?? "000000";
  const a = was.face;
  const b = now.face;
  if (!fontsChange(was, now, op)) return false;
  if (a === null || b === null) return (a === null) === (b === null);
  if (b.size !== a.size && b.size !== null) op.size = b.size;
  for (const [mark, field] of [
    ["bold", "bold"],
    ["italic", "italic"],
  ] as const)
    if (a.marks.includes(mark) !== b.marks.includes(mark)) op[field] = b.marks.includes(mark);
  const other = (f: NonNullable<Row["face"]>): string =>
    f.marks.filter((m) => m !== "bold" && m !== "italic").join(" ");
  return other(a) === other(b);
}

const UNSIZED =
  /^(.*?)((?:(?:^| )(?:bold|italic|underlined|struck through|superscript|subscript))*)$/u;

/** Row `r` of a line with no size, its font and marks read from the words that stand in the face's place. */
function unsized(r: Row): Row {
  const words = r.rest.split(" · ");
  const at = words.findIndex((w) => !LIST_ITEM.test(w));
  const [, font = "", marks = ""] = UNSIZED.exec(words[at] ?? "") ?? [];
  return {
    ...r,
    face: { font: font === "" ? null : font, size: null, marks: marksIn(marks) },
    rest: words.filter((_, k) => k !== at).join(" · "),
  };
}

/** A word that may be a typeface's name: capital or of a script with no capitals, with no figure and no mark in it. */
const NAME = /^(?!(?:Bold|Italic|Underlined)\b)[\p{Lu}\p{Lo}][^\p{N}"⟨⟩]*$/u;

/** `typed` with a typeface named alone, "SimHei · 11", read as one where the line `shown` named one for each script. */
function namedAlone(shown: Row, typed: Row): Row {
  const had = shown.rest.split(" · ");
  const words = typed.rest.split(" · ");
  const [name = "", size = "", ...more] = words.filter((w) => !had.includes(w));
  const sized = faceOf(size);
  const all = Object.keys(shown.fonts).length > 0 && Object.keys(typed.fonts).length === 0 && typed.face === null;
  if (!all || sized === null || sized.font !== null || more.length > 0 || !NAME.test(name)) return typed;
  return { ...typed, face: { ...sized, font: name }, rest: words.filter((w) => w !== name && w !== size).join(" · ") };
}

/**
 * The two rows of a style as rowOutcome compares them. A file that gives a style no size, as other programs write it,
 * shows its font and marks alone, "Arial bold", or no face: a face typed there is read against that one, and "Georgia"
 * typed for "Arial" is the new font.
 */
export function againstUnsized(shown: Row, typed: Row): readonly [Row, Row] {
  if (shown.face !== null) return [shown, namedAlone(shown, typed)];
  if (typed.face === null && typed.rest === shown.rest) return [shown, typed];
  const was = unsized(shown);
  if (typed.face !== null) return [was, typed];
  const now = unsized(typed);
  // A word typed alone where the line shows no font may be any word: it is refused with the form a face takes.
  return was.face?.font === null && now.face?.font !== null ? [shown, typed] : [was, now];
}

/** The set_paragraph that takes a style from `was` to `now`, its fields only those that changed. */
export function changeOf(row: Row, next: Row, anchor: AnchorId): SetParagraph | null {
  const was = row.spacing;
  const now = next.spacing;
  const op: Op = {
    op: "set_paragraph",
    anchor,
    toStyle: true,
  };
  faceChange(row, next, op);
  const language = languageChange(row, next);
  if (language !== undefined) op.language = language;
  if (now.before !== was.before) op.spaceBefore = now.before;
  if (now.after !== was.after) op.spaceAfter = now.after;
  if (now.line !== was.line) op.lineSpacing = now.line;
  if (now.keep !== was.keep) op.keepWithNext = now.keep;
  if ((now.pageBreak ?? false) !== (was.pageBreak ?? false))
    op.pageBreakBefore = now.pageBreak ?? false;
  if ((now.lines ?? false) !== (was.lines ?? false)) op.keepLines = now.lines ?? false;
  if (now.align !== was.align) op.align = now.align;
  if (now.border !== was.border || (now.border !== "none" && now.color !== was.color)) {
    op.border = now.border;
    if (now.border !== "none" && now.color !== "AUTO") op.borderColor = now.color;
  }
  if (now.shade !== was.shade) op.shade = now.shade;
  return Object.keys(op).length > 3 ? op : null;
}

/**
 * The languages line `now` names, one of each kind (core/styles/slots.ts): of two, the one line `was` did not name,
 * else the later, as of two spacing words the later.
 */
export function languagesOf(was: Row, now: Row): string[] {
  const kept = now.langs.filter((t) => was.langs.includes(t));
  const bySlot = new Map<LanguageSlot, string>();
  for (const tag of [...kept, ...now.langs.filter((t) => !kept.includes(t))])
    bySlot.set(languageSlot(tag), tag);
  return [...bySlot.values()].sort();
}

/** The style's own languages as set_paragraph names them, its line gone from `was` to `now`; undefined if alike. */
export function languageChange(was: Row, now: Row): string | null | undefined {
  const before = languagesOf(was, was);
  const after = languagesOf(was, now);
  if (before.join() === after.join()) return undefined;
  return after.length === 0 ? null : after.join(", ");
}

/** A lang word of line `now` that names no language tag, where `was` did not have it; null when there is none. */
export function langSlip(was: Row, now: Row): string | null {
  const unread = now.rest.split(" · ").find(unreadLangWord);
  const fresh = now.langs.find((t) => !was.langs.includes(t) && !LANGUAGE_TAGS.test(t));
  const word = unread ?? (fresh === undefined ? undefined : `lang ${fresh}`);
  return word === undefined ? null : `${word} is not written: write ${langForm(word)}.`;
}
