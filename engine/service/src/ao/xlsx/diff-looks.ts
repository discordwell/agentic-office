// format.md against its layout: a look line's added and removed words as one sheet.format target, a new line's words
// as another, a changed width as a width target, and a width taken off as the sheet's default one (diff-widths.ts). A
// word replaces the word of the same kind it stands for (a fill another fill), and a second line for a range adds its
// words to the first's, each replacing the word of its kind. Words a target cannot set are named, but for those a line
// states as its cells have them already. `plain` takes off every word a target sets but those its line states with
// it, and the border and the indent its cells have or an earlier line gives them; a cell's `plain` line removed gives the cell the look of the whole column or row it is in, as a cell with no
// line of its own reads.
import { formatA1, parseA1, type Area, type LookPart } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { bordersOf, borderTyped, isBorder } from "./borders.ts";
import type { From, Problem, SheetEdit } from "./edits.ts";
import { AS_WRITTEN, madeProp, propOf, type Props } from "./look-props.ts";
import { PLAIN, type LookLine, type LooksLayout } from "./looks.ts";
import { rulesOf, type ManyLine } from "./many-rules.ts";
import { isMany } from "./rule-groups.ts";
import { readRule, ruleEdits, type RuleLine } from "./rules.ts";
import { widthEdits } from "./diff-widths.ts";
import { kindOf, SHOWN_ONLY, shownLooks, type ShownLooks } from "./shown.ts";
import { noneOf, takenOff, without } from "./taken-off.ts";

const PATH = "format.md";

interface Read {
  readonly sheet: string;
  readonly line: number;
  /** Every line for the range, the first's and any written after it. */
  readonly lines: readonly number[];
  readonly range: string;
  readonly words: string[];
  /** Its words that take a kind of word off, `no size`. */
  readonly none: readonly string[];
  readonly text: string;
  /** Each word a later line for the range gives, by the line it stands on. */
  readonly later?: ReadonlyMap<string, { readonly line: number; readonly text: string }>;
  /** The agent removed the line. */
  readonly gone?: true;
}

/** `words` with each of `later` in place of the word of its kind, the new kinds after. */
const over = (words: readonly string[], later: readonly string[]): string[] => [
  ...words.filter((w) => !later.some((x) => kindOf(x) === kindOf(w))),
  ...later,
];

/** The file's look lines, one read a range: a second line for a range is read into the first. */
function linesOf(text: string, problems: Problem[], rules: RuleLine[], many: ManyLine[]): Read[] {
  const out: Read[] = [];
  const byKey = new Map<string, number>();
  let sheet: string | null = null;
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = raw.trim();
    if (t.startsWith("## ")) sheet = t.slice(3).trim();
    if (t === "" || t.startsWith("#")) continue;
    if (sheet !== null && isMany(t)) {
      many.push({ sheet, line: k + 1, text: t });
      continue;
    }
    const rule = sheet === null ? null : readRule(sheet, k + 1, t);
    if (typeof rule === "string") problems.push({ file: PATH, line: k + 1, text: t, why: rule });
    if (rule !== null) {
      if (typeof rule !== "string") rules.push(rule);
      continue;
    }
    const m = /^(widths(?=[: ])|\d+:\d+|[A-Za-z]{1,3}\d*(?::[A-Za-z]{1,3}\d*)?):?\s+(.*)$/u.exec(
      t,
    );
    if (m === null || sheet === null) {
      problems.push({
        file: PATH,
        line: k + 1,
        text: t,
        why:
          sheet === null
            ? "a look line goes under its sheet's ## heading"
            : "a look line is `A4:H4: bold · fill RRGGBB`",
      });
      continue;
    }
    const range = m[1] === "widths" ? "widths" : (m[1] ?? "").toUpperCase();
    const typed = (m[2] ?? "")
      .split(" · ")
      .map((w) => w.trim())
      .filter((w) => w !== "")
      .flatMap(borderTyped);
    const words = typed.filter((w) => noneOf(w) === null);
    const none = typed.filter((w) => noneOf(w) !== null);
    const first = byKey.get(`${sheet}!${range}`);
    const was = first === undefined ? undefined : out[first];
    if (first !== undefined && was !== undefined)
      out[first] = {
        ...was,
        lines: [...was.lines, k + 1],
        words: over(without(was.words, none), words),
        none: [...was.none, ...none],
        later: new Map([...(was.later ?? []), ...typed.map((w) => [w, { line: k + 1, text: t }] as const)]),
      };
    else {
      byKey.set(`${sheet}!${range}`, out.length);
      out.push({ sheet, line: k + 1, lines: [k + 1], range, words, none, text: t });
    }
  }
  return out;
}

/** "B:D 12" as the columns and the width; null when the word is none. */
/** The parts of `a` outside `r`. */
function minus(a: Area, r: Area): Area[] {
  if (r.right < a.left || r.left > a.right || r.bottom < a.top || r.top > a.bottom) return [a];
  const [top, bottom] = [Math.max(a.top, r.top), Math.min(a.bottom, r.bottom)];
  return [
    ...(a.top < r.top ? [{ ...a, bottom: r.top - 1 }] : []),
    ...(a.bottom > r.bottom ? [{ ...a, top: r.bottom + 1 }] : []),
    ...(a.left < r.left ? [{ top, bottom, left: a.left, right: r.left - 1 }] : []),
    ...(a.right > r.right ? [{ top, bottom, left: r.right + 1, right: a.right }] : []),
  ];
}

/** Whether a line gives a cell a word of `word`'s kind, or a `like`, which gives a cell its whole look. */
const gives = (r: Read, word: string): boolean =>
  r.words.some((w) => kindOf(w) === kindOf(word) || w.startsWith("like "));

/**
 * The cells of a removed line's range that no line now in the file gives `word` or another of its kind, each look it
 * took off them by the ranges left. A line's range changed in place keeps its look on the cells it still names.
 */
function leftOver(l: LookLine, reads: readonly Read[]): Map<string, string[]> {
  const out = new Map<string, string[]>();
  const a = parseA1(l.range);
  if (!a.ok) return out;
  for (const word of l.words) {
    let left = [a.range];
    for (const r of reads) {
      const b = r.sheet === l.sheet && gives(r, word) ? parseA1(r.range) : null;
      if (b?.ok === true) left = left.flatMap((x) => minus(x, b.range));
    }
    for (const x of left) {
      const range = formatA1(x, null);
      out.set(range, [...(out.get(range) ?? []), word]);
    }
  }
  return out;
}

/**
 * The line's words as props, with a problem for each word no target sets. A shown word a line adds that every cell of
 * its range has already asks for nothing; one it adds or drops otherwise is named once, with where it can be set.
 */
function wordsAsProps(
  r: Read,
  words: { readonly added: readonly string[]; readonly removed: readonly string[] },
  shown: ShownLooks,
  problems: Problem[],
  made: readonly string[] = [],
): Props {
  const props: Props = {};
  const why: { readonly text: string; readonly words: readonly string[] }[] = [];
  const refused = (text: string | null, of: readonly string[]): void => {
    if (text !== null) why.push({ text, words: of });
  };
  for (const w of made) if (!isBorder(w)) refused(madeProp(w, r.words, props), [w]);
  const turned = (list: readonly string[], on: boolean): void => {
    // An indent the line states no more is taken off as it stands: no cell is needed to copy its absence from.
    if (!on && list.some((w) => kindOf(w) === "indent")) props.indent = 0;
    const unset = list.filter(
      (w) =>
        SHOWN_ONLY.test(w) &&
        !made.includes(w) &&
        (on ? !shown.every(r.sheet, r.range, w) : !["indent", "border"].includes(kindOf(w))),
    );
    if (unset.length > 0) refused(shown.why(r.sheet, r.range, unset, r.words, on), unset);
    for (const w of list.filter((x) => !SHOWN_ONLY.test(x) && !isBorder(x)))
      refused(propOf(w, on, props), [w]);
  };
  const off = words.removed.filter((w) => !words.added.some((x) => kindOf(x) === kindOf(w)));
  turned(words.added, true);
  turned(off, false);
  // `border` alone is copied from a cell that has one (copiedEdits) but where the save makes it.
  const drawn = words.added.filter((w) => isBorder(w) && (w !== "border" || made.includes(w)));
  const copied = r.words.includes("border") && !made.includes("border");
  const border = bordersOf(drawn, copied ? [] : off);
  if (typeof border === "string") refused(border, drawn);
  else if (border !== null) props.border = drawn.join() === "border" ? true : border;
  // A removed line is in the file no more: its number is the layout's.
  const place = { file: PATH, line: r.line, text: r.text, ...(r.gone === true ? { anew: true as const } : {}) };
  for (const y of why)
    problems.push({ ...place, ...y.words.map((w) => r.later?.get(w)).find((l) => l !== undefined), why: y.text, words: y.words });
  return props;
}

/**
 * Whether a line names a number format, or `plain`, which names none of a look's words: `like` of a cell with no
 * number format of its own, on a line that names neither, leaves each cell the number format it has.
 */
const namesNumber = (words: readonly string[]): boolean =>
  words.some((w) => kindOf(w) === "number" || w === PLAIN);

/** The part of a look each shown word names: a save sets it only from a cell that has it. */
const PART: { readonly [kind: string]: LookPart } = {
  border: "border",
  underlined: "underline",
  struck: "strike",
  size: "size",
  font: "font",
  indent: "indent",
  align: "align",
};
/** An indent is written with the side its text is aligned to, so a cell gives one with the other. */
const KINDS: { readonly [P in LookPart]: readonly string[] } = {
  border: ["border", "top border", "bottom border"],
  underline: ["underlined"],
  strike: ["struck"],
  size: ["size"],
  font: ["font"],
  indent: ["indent", "align"],
  align: ["align"],
};
const partsOf = (words: readonly string[]): LookPart[] => [
  ...new Set(words.flatMap((w) => PART[kindOf(w)] ?? [])),
];
/** Of the words a line states no more, those a save takes off with the look of a cell that has none of their kind. */
const fromBare = (gone: readonly string[]): string[] =>
  gone.filter((w) => /^(?:size|font|underlined|struck|align)$/u.test(kindOf(w)));

/**
 * The shown words a line adds that some cells of its range lack, or those it states no more, set on the cells from
 * a cell that shows the line's words of each such part: each cell takes that part of that cell's look, its border, size
 * or font, and keeps all else of its own, a part the line names but does not change too. One cell gives every part
 * where one has them; else each part comes from a cell of its own. None where a part has no cell, or a line that adds
 * one gives a whole look or a table.
 */
function copiedEdits(
  r: Read,
  words: { readonly unset: readonly string[]; readonly dropped: readonly string[] },
  shown: ShownLooks,
  from: From,
): Extract<SheetEdit, { kind: "look" }>[] {
  if (words.unset.length > 0 && r.words.some((w) => kindOf(w) === "like" || kindOf(w) === "table")) return [];
  const wanted = partsOf([...words.unset, ...words.dropped]).map((part) => ({ part, kinds: KINDS[part] }));
  if (wanted.length === 0) return [];
  const sources = shown.sources(r.sheet, r.range, r.words, wanted);
  if (sources === null) return [];
  return sources.flatMap((s) => {
    const added = words.unset.filter((w) => s.parts.some((part) => PART[kindOf(w)] === part));
    const copied = added.length === 0 ? {} : { copied: { words: added, to: s.to, from: s.from } };
    return s.to.map((range) => ({
      kind: "look" as const,
      sheet: r.sheet,
      target: { range, like: s.from, only: [...s.parts] },
      from,
      ...copied,
    }));
  });
}

/**
 * The words of the file's line for the whole rows, else the whole columns, that hold every cell of `l`'s range: the
 * look its cells read as once their own line is gone. None when no one line holds them all.
 */
function wholeWords(l: LookLine, reads: readonly Read[]): readonly string[] {
  const a = parseA1(l.range);
  if (!a.ok) return [];
  const holds = (r: Read, whole: RegExp): boolean => {
    const b = r.sheet === l.sheet && whole.test(r.range) ? parseA1(r.range) : null;
    if (b?.ok !== true) return false;
    const [x, y] = [a.range, b.range];
    return x.top >= y.top && x.bottom <= y.bottom && x.left >= y.left && x.right <= y.right;
  };
  const row = reads.find((r) => holds(r, /^\d+:\d+$/u));
  return (row ?? reads.find((r) => holds(r, /^[A-Z]{1,3}:[A-Z]{1,3}$/u)))?.words ?? [];
}

/**
 * The look a removed line's cells read as once it is gone: the words of the file's lines that hold its whole range, a
 * later line's word in place of an earlier one's of its kind. A shown word it took off is set with a cell of this look.
 */
function leftWords(l: LookLine, reads: readonly Read[]): string[] {
  const a = parseA1(l.range);
  if (!a.ok) return [];
  let words: string[] = [];
  for (const r of reads) {
    const b = r.sheet === l.sheet && r.range !== "widths" ? parseA1(r.range) : null;
    if (b?.ok !== true) continue;
    const [x, y] = [a.range, b.range];
    if (x.top >= y.top && x.bottom <= y.bottom && x.left >= y.left && x.right <= y.right)
      words = over(words, r.words);
  }
  return words;
}

export function looksEdits(
  base: LooksLayout,
  text: string,
  model: WorkbookModel,
): { readonly edits: SheetEdit[]; readonly problems: Problem[] } {
  const problems: Problem[] = [];
  const edits: SheetEdit[] = [];
  const seen = new Set<string>();
  const rules: RuleLine[] = [];
  const shown = shownLooks(model);
  const many: ManyLine[] = [];
  const reads = linesOf(text, problems, rules, many);
  const names = new Set(model.names.map((n) => n.name.toLowerCase()));
  const now = [...rules, ...rulesOf(base.many, many, problems)].toSorted((a, b) => a.line - b.line);
  ruleEdits(base.rules, now, names, edits, problems);
  for (const r of reads) {
    const key = `${r.sheet}!${r.range}`;
    seen.add(key);
    const was = base.lines.get(key)?.words ?? [];
    if (r.range === "widths") {
      widthEdits(r, was, model, edits, problems);
      continue;
    }
    const added = r.words.filter((w) => !was.includes(w));
    // A line that comes to give `like B12` gives the range that cell's whole look: the words it replaces are not taken
    // off after it, or `B13: like B12` over `B13: bold` would take off the bold B12 gives.
    const likeAdded = added.some((w) => kindOf(w) === "like");
    const off = takenOff(r, added.includes(PLAIN), reads, shown);
    const kinds = r.words.map(kindOf);
    const removed = likeAdded ? [] : [...new Set([...was, ...off])].filter((w) => !kinds.includes(kindOf(w)));
    const from = { file: PATH, lines: r.lines, before: was.join(" · "), after: [...r.words, ...r.none].join(" · ") };
    // A shown word the line adds that some cells lack gives those cells that part of the look of a cell with the
    // line's shown words, every one, and one it states no more that part of a cell with none. Each cell keeps all
    // else it has, what the folder does not show too: its vertical alignment, its protection, its cell style.
    const unset = added.filter((w) => SHOWN_ONLY.test(w) && !shown.every(r.sheet, r.range, w));
    const dropped = fromBare(removed);
    const bared = copiedEdits(r, { unset: [], dropped }, shown, from);
    let copies = copiedEdits(r, { unset, dropped: [] }, shown, from);
    // A size, an indent or a border is said whole by its word: one that no cell has for a save to copy is written as
    // it stands, `border` as a thin line on each edge, and the line's other shown words are copied without it.
    const made = copies.length === 0 ? unset.filter((w) => AS_WRITTEN.includes(kindOf(w))) : [];
    const rest = unset.filter((w) => !made.includes(w));
    if (made.length > 0) copies = copiedEdits(r, { unset: rest, dropped: [] }, shown, from);
    edits.push(...bared, ...copies);
    const asked =
      copies.length === 0 ? added : added.filter((w) => !unset.includes(w) || made.includes(w));
    const gone = bared.length === 0 ? removed : removed.filter((w) => !dropped.includes(w));
    const props = wordsAsProps(r, { added: asked, removed: gone }, shown, problems, made);
    if (Object.keys(props).length === 0) continue;
    const copied = copies[0]?.copied;
    const more = copied === undefined ? {} : { copied };
    // `like B12 · wrap` gives B12's whole look, then the wrap over it: a target takes a like or words, not both.
    // A cell with no number format of its own has none to give: under its look each cell keeps the one it has,
    // unless the line names a number format or `plain`.
    const { like: whole, ...over } = props;
    const kept =
      whole === undefined || namesNumber(r.words) || shown.numbered(r.sheet, whole)
        ? {}
        : { keepNumber: true as const };
    const parts =
      whole === undefined
        ? [props]
        : Object.keys(over).length === 0
          ? [{ ...props, ...kept }]
          : [{ like: whole, ...kept }, over];
    for (const p of parts)
      edits.push({ kind: "look", sheet: r.sheet, target: { range: r.range, ...p }, from, ...more });
  }
  // A look line removed clears its look from the cells no line in the file gives it now, in calls before the rest.
  const clears: SheetEdit[] = [];
  for (const [key, l] of base.lines) {
    if (seen.has(key)) continue;
    if (l.range === "widths") {
      const line = { sheet: l.sheet, line: l.line, lines: [l.line], words: [] };
      widthEdits(line, l.words, model, clears, problems, true);
      continue;
    }
    for (const [range, removed] of leftOver(l, reads)) {
      const part = { ...l, range };
      const text = `${range}: ${removed.join(" · ")}`;
      const words = leftWords(part, reads);
      const place = { sheet: l.sheet, line: l.line, lines: [l.line], range };
      const gone: Read = { ...place, words, none: [], text, gone: true };
      const added = removed.includes(PLAIN) ? wholeWords(part, reads) : [];
      // Words taken off part of the line's range name that part.
      const before = range === l.range ? removed.join(" · ") : text;
      const from = { file: PATH, lines: [l.line], before, after: "", gone: true } as const;
      const dropped = fromBare(removed);
      const bared = copiedEdits(gone, { unset: [], dropped }, shown, from);
      const rest = bared.length === 0 ? removed : removed.filter((w) => !dropped.includes(w));
      const props = wordsAsProps(gone, { added, removed: rest }, shown, problems);
      clears.push(...bared);
      if (Object.keys(props).length > 0)
        clears.push({ kind: "look", sheet: l.sheet, target: { range, ...props }, from });
    }
  }
  return { edits: [...clears, ...edits], problems };
}
