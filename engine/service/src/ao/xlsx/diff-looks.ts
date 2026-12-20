// format.md against its layout: a look line's added and removed words as one sheet.format target, a new line's words
// as another, a changed width as a width target. A word replaces the word of the same kind it stands for (a fill
// another fill), and a second line for a range adds its words to the first's, each replacing the word of its kind.
// Words a target cannot set are named, but for those a line states as its cells have them already. `plain` takes off
// every word a target sets but those its line states with it; a cell's `plain` line removed gives the cell the look
// of the whole column or row it is in, as a cell with no line of its own reads.
import type { FormatTargetInput } from "@agentic-office/contracts";
import { formatA1, parseA1, type Area, type LookPart } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";
import type { From, Problem, SheetEdit } from "./edits.ts";
import { PLAIN, type LookLine, type LooksLayout } from "./looks.ts";
import { readRule, ruleEdits, type RuleLine } from "./rules.ts";
import { SHOWN_ONLY, shownLooks, type ShownLooks } from "./shown.ts";

const PATH = "format.md";
const HEX = /^[0-9A-Fa-f]{6}$/u;

type Props = { -readonly [K in keyof FormatTargetInput]?: FormatTargetInput[K] };

/** A word's prop as set, or as taken off; a string says why the word sets none. Shown words are the caller's. */
function propOf(word: string, on: boolean, props: Props): string | null {
  const [head = "", ...rest] = word.split(" ");
  const value = rest.join(" ");
  if (word === PLAIN && on) {
    props.numberFormat ??= "General";
    for (const k of ["bold", "italic", "wrap"] as const) props[k] ??= false;
    for (const k of ["color", "fill"] as const) props[k] ??= null;
  } else if (word === PLAIN) return null;
  else if (word === "bold" || word === "italic" || word === "wrap") props[word] = on;
  else if (head === "number") props.numberFormat = on ? value : "General";
  else if (head === "color" || head === "fill") {
    if (on && !HEX.test(value)) return `"${word}" needs a colour as six hex digits, ${head} RRGGBB`;
    props[head] = on ? value.toUpperCase() : null;
  } else if (head === "align") {
    if (!on)
      return "an alignment is changed to another (align left, center or right), not taken off";
    props.align = value as "left" | "center" | "right";
  } else if (head === "like" && on) props.like = value;
  else if (head === "table" && on) props.table = tableOf(rest);
  else if (head === "table")
    return `a save makes a table but neither removes nor moves one: write \`${word}\` back on its line`;
  else
    return `"${word}" is no word of a look: number, bold, italic, color, fill, align, wrap, plain, like, table`;
  return null;
}

/** `table` alone, or `table <name> [<style>]`. */
const tableOf = (rest: readonly string[]): NonNullable<Props["table"]> =>
  rest.join(" ") === ""
    ? true
    : { name: rest[0] ?? "", ...(rest[1] === undefined ? {} : { style: rest[1] }) };

interface Read {
  readonly sheet: string;
  readonly line: number;
  /** Every line for the range, the first's and any written after it. */
  readonly lines: readonly number[];
  readonly range: string;
  readonly words: string[];
  readonly text: string;
}

/** A word's kind, which a word of the same kind replaces: its first word, a width's columns. */
const kindOf = (word: string): string => word.split(" ")[0] ?? word;

/** `words` with each of `later` in place of the word of its kind, the new kinds after. */
const over = (words: readonly string[], later: readonly string[]): string[] => [
  ...words.filter((w) => !later.some((x) => kindOf(x) === kindOf(w))),
  ...later,
];

/** The file's look lines, one read a range: a second line for a range is read into the first. */
function linesOf(text: string, problems: Problem[], rules: RuleLine[]): Read[] {
  const out: Read[] = [];
  const byKey = new Map<string, number>();
  let sheet: string | null = null;
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = raw.trim();
    if (t.startsWith("## ")) sheet = t.slice(3).trim();
    if (t === "" || t.startsWith("#")) continue;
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
    const words = (m[2] ?? "")
      .split(" · ")
      .map((w) => w.trim())
      .filter((w) => w !== "");
    const first = byKey.get(`${sheet}!${range}`);
    const was = first === undefined ? undefined : out[first];
    if (first !== undefined && was !== undefined)
      out[first] = { ...was, lines: [...was.lines, k + 1], words: over(was.words, words) };
    else {
      byKey.set(`${sheet}!${range}`, out.length);
      out.push({ sheet, line: k + 1, lines: [k + 1], range, words, text: t });
    }
  }
  return out;
}

/** "B:D 12" as the columns and the width; null when the word is none. */
function widthOf(word: string): { cols: string; width: number | "fit" } | null {
  const m = /^([A-Z]{1,3}(?::[A-Z]{1,3})?) (fit|\d+(?:\.\d+)?)$/iu.exec(word);
  if (m === null) return null;
  // A width target sets its range's columns. A number needs row 1 alone to name them, as a whole column counts every
  // row's cell against a call's limit; fit measures the cells, so it takes the whole columns.
  const [a = "A", z = a] = (m[1] ?? "").toUpperCase().split(":");
  const fit = m[2] === "fit";
  return { cols: fit ? `${a}:${z}` : `${a}1:${z}1`, width: fit ? "fit" : Number(m[2]) };
}

function widthEdits(
  r: Read,
  before: readonly string[],
  edits: SheetEdit[],
  problems: Problem[],
): void {
  const was = new Set(before);
  for (const w of r.words) {
    if (was.has(w)) continue;
    const width = widthOf(w);
    if (width === null) {
      problems.push({
        file: PATH,
        line: r.line,
        text: w,
        why: "a width is a column and a number of characters, `C 14`, `C:E 12` or `C fit`",
      });
      continue;
    }
    const target: FormatTargetInput = { range: width.cols, width: width.width };
    edits.push({
      kind: "look",
      sheet: r.sheet,
      target,
      from: { file: PATH, lines: r.lines, before: before.join(" · "), after: w },
    });
  }
}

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
): Props {
  const props: Props = {};
  const why: string[] = [];
  const turned = (list: readonly string[], on: boolean): void => {
    const unset = list.filter(
      (w) => SHOWN_ONLY.test(w) && (!on || !shown.every(r.sheet, r.range, w)),
    );
    if (unset.length > 0) why.push(shown.why(r.sheet, r.range, unset, r.words, on));
    for (const w of list.filter((x) => !SHOWN_ONLY.test(x))) {
      const y = propOf(w, on, props);
      if (y !== null) why.push(y);
    }
  };
  turned(words.added, true);
  turned(
    words.removed.filter((w) => !words.added.some((x) => kindOf(x) === kindOf(w))),
    false,
  );
  for (const y of why) problems.push({ file: PATH, line: r.line, text: r.text, why: y });
  return props;
}

/**
 * Whether a line names a number format, or `plain`, which names none of a look's words: a look ao copies for a line
 * that names neither leaves each cell the number format it has, as a date, percentage or time typed there keeps its own.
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
const partsOf = (words: readonly string[]): LookPart[] => [
  ...new Set(words.filter((w) => SHOWN_ONLY.test(w)).flatMap((w) => PART[kindOf(w)] ?? [])),
];

/**
 * A line's shown words some cells of its range lack, set on those cells from a cell whose shown words are the
 * line's: each cell takes those parts of that cell's look, its border, size or font, and keeps all else of its own, its
 * number format, fill, bold and colour. None where no cell has those shown words, or the line gives a whole look or a
 * table.
 */
function copiedEdits(
  r: Read,
  unset: readonly string[],
  shown: ShownLooks,
  from: From,
): Extract<SheetEdit, { kind: "look" }>[] {
  if (r.words.some((w) => kindOf(w) === "like" || kindOf(w) === "table")) return [];
  const c = shown.copied(r.sheet, r.range, r.words.filter((w) => SHOWN_ONLY.test(w)));
  if (c === null) return [];
  const only = partsOf(r.words);
  const copied = { words: unset, to: c.to, from: c.from };
  const look = (target: FormatTargetInput) =>
    ({ kind: "look", sheet: r.sheet, target, from, copied }) as const;
  return c.to.flatMap((range) => [
    look({ range, like: c.from, only }),
  ]);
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
  const reads = linesOf(text, problems, rules);
  ruleEdits(base.rules, rules, edits, problems);
  for (const r of reads) {
    const key = `${r.sheet}!${r.range}`;
    seen.add(key);
    const was = base.lines.get(key)?.words ?? [];
    if (r.range === "widths") {
      widthEdits(r, was, edits, problems);
      continue;
    }
    const added = r.words.filter((w) => !was.includes(w));
    // A line that comes to give `like B12` gives the range that cell's whole look: the words it replaces are not taken
    // off after it, or `B13: like B12` over `B13: bold` would take off the bold B12 gives.
    const likeAdded = added.some((w) => kindOf(w) === "like");
    const removed = likeAdded ? [] : was.filter((w) => !r.words.includes(w));
    const from = { file: PATH, lines: r.lines, before: was.join(" · "), after: r.words.join(" · ") };
    // A line the folder showed for these very cells states their whole look: where it adds a shown word they lack, as
    // one copied from another range does, they take the whole look of a cell that has the line's words, every one. A
    // line for a range the folder showed no line for adds its words to what its cells have, each cell's own look kept.
    const unset = added.filter((w) => SHOWN_ONLY.test(w) && !shown.every(r.sheet, r.range, w));
    const like =
      unset.length === 0 || !base.lines.has(key) ? null : shown.like(r.sheet, r.words);
    if (like !== null) {
      // The line names no number format and takes none off: each cell keeps its own under the copied look.
      const keep = namesNumber(r.words) || namesNumber(removed) ? {} : { keepNumber: true as const };
      edits.push({ kind: "look", sheet: r.sheet, target: { range: r.range, like, ...keep }, from });
      continue;
    }
    // One it adds that some cells lack gives those cells that part of the look of a cell with the line's shown
    // words, every one; a range too large to look through takes it whole from a cell whose look is the line's.
    const copies = unset.length > 0 ? copiedEdits(r, unset, shown, from) : [];
    const source = unset.length > 0 && copies.length === 0 ? shown.like(r.sheet, r.words) : null;
    if (source !== null && !r.words.some((w) => kindOf(w) === "like" || kindOf(w) === "table"))
      copies.push({
        kind: "look",
        sheet: r.sheet,
        target: { range: r.range, like: source, only: partsOf(r.words) },
        from,
        copied: { words: unset, to: [r.range], from: source },
      });
    edits.push(...copies);
    const asked = copies.length === 0 ? added : added.filter((w) => !unset.includes(w));
    const props = wordsAsProps(r, { added: asked, removed }, shown, problems);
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
    if (seen.has(key) || l.range === "widths") continue;
    for (const [range, removed] of leftOver(l, reads)) {
      const part = { ...l, range };
      const text = `${range}: ${removed.join(" · ")}`;
      const words = leftWords(part, reads);
      const gone: Read = { sheet: l.sheet, line: l.line, lines: [l.line], range, words, text };
      const added = removed.includes(PLAIN) ? wholeWords(part, reads) : [];
      const props = wordsAsProps(gone, { added, removed }, shown, problems);
      if (Object.keys(props).length > 0)
        clears.push({
          kind: "look",
          sheet: l.sheet,
          target: { range, ...props },
          // Words taken off part of the line's range name that part.
          from: {
            file: PATH,
            lines: [l.line],
            before: range === l.range ? removed.join(" · ") : text,
            after: "",
            gone: true,
          },
        });
    }
  }
  return { edits: [...clears, ...edits], problems };
}
