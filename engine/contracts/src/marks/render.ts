// A block's tokens in the inline notation, every escapable character escaped: escape.ts then takes off each
// backslash the reader does not need. Marks print only where they differ from the paragraph style's own. **, * and
// ~~ never sit on whitespace at a span's edge, where CommonMark's delimiters cannot open or close; <u>, <sup> and
// <sub> keep it, so an underlined blank prints as one.
import type { InlineToken, Mark, RunLook } from "../projection.ts";
import { readFace } from "./look.ts";
import { FACED, MARK_ORDER, parseInline } from "./parse.ts";
import { ESCAPABLE, LABEL_HEAD, NBSP } from "./scan.ts";

const MARKDOWN: Readonly<Record<Mark, string>> = {
  b: "**",
  i: "*",
  s: "~~",
  u: "<u>",
  sup: "<sup>",
  sub: "<sub>",
};
/** Where Markdown's runs would pair otherwise, as around words whose marks cross: the tags pair by name alone. */
const TAGGED: Readonly<Record<Mark, string>> = { ...MARKDOWN, b: "<b>", i: "<i>", s: "<s>" };
const closer = (open: string): string => (open.startsWith("<") ? `</${open.slice(1)}` : open);
/** The marks Markdown writes as delimiter runs. */
const DELIMITED: readonly Mark[] = ["b", "i", "s"];

/** One printable piece and the marks it prints inside. `free`: an atom, ⇥ or ↵, which carries no marks itself. */
interface Item {
  readonly text: string | null;
  readonly raw: string;
  readonly free: boolean;
  marks: Mark[];
  /** The face words of the [ ]{…} span it prints in, "" for none. */
  face: string;
  /**
   * A tab's own face words and highlight, and whether it is underlined: it prints in the face around it only where
   * that shows its highlight, and in <u> only when it is underlined itself.
   */
  readonly tab?: { readonly face: string; readonly highlight: string; readonly u: boolean };
  /** A field where faces show: it prints in the span of its own face, as a word does, not in the one around it. */
  readonly faced?: true;
}

/** The highlight a span's face words give, "none" for none. */
const highlightIn = (words: string): string => (readFace(words)?.highlight ?? "none").toLowerCase();

/** The face words a text of that look prints in a span, "" for none: the folder's, relative to its line. */
export type FaceOf = (look: RunLook | undefined, text?: string) => string;

const WHITE = /^\s+$/u;
const isWhite = (it: Item | undefined): boolean => it?.text !== null && WHITE.test(it?.text ?? "");

/** A character that escapeAll writes otherwise than it is. */
const WRITTEN_OTHERWISE = new RegExp(`[${RegExp.escape([...ESCAPABLE, NBSP, "\n", "\r"].join(""))}]`, "u");

/** Text as the folder writes it: ⍽ for a no-break space, a backslash before every escapable character. */
export function escapeAll(text: string): string {
  if (!WRITTEN_OTHERWISE.test(text)) return text;
  let out = "";
  for (const ch of text) {
    if (ch === NBSP) out += "⍽";
    else if (ESCAPABLE.has(ch)) out += `\\${ch}`;
    else if (ch === "\n" || ch === "\r") out += " ";
    else out += ch;
  }
  return out;
}

/**
 * Words somebody typed, as a line writes them: whatever they look like, they read back as these words, less the spaces
 * after them. They are of one line, so a line's end in them is a space. A tab is ⇥; the signs ⇥ and ↵ themselves are a
 * tab and a line break in a document, which has no such letters of ao's, nor a word in ⟦ ⟧.
 */
export function plain(words: string): string {
  const own = words.replace(/^[\n\r]+|[ \n\r]+$/gu, "");
  const first = own.search(/[^ ]|$/u);
  const label = LABEL_HEAD.test(own.slice(first)) ? "\\" : "";
  return `${own.slice(0, first)}${label}${escapeAll(own.slice(first)).replaceAll("\t", "⇥")}`;
}

/** An atom as the folder spells it: a note reference as [^n] or [^en], every other atom as the core's token. */
export function atomText(token: string): string {
  const note = /^⟦(fn|en) (\S+)⟧$/u.exec(token);
  if (note === null) return token;
  return `[^${note[1] === "en" ? "e" : ""}${note[2] ?? ""}]`;
}

function balanced(target: string): boolean {
  let depth = 0;
  for (const ch of target) {
    if (ch === "(") depth++;
    else if (ch === ")" && --depth < 0) return false;
  }
  return depth === 0;
}

export function linkTarget(target: string): string {
  return /[\s<>]/u.test(target) || !balanced(target) ? `<${target}>` : target;
}

const without = (marks: readonly Mark[], drop: readonly Mark[]): Mark[] =>
  marks.filter((m) => !drop.includes(m));

/** Each text character of the tokens, a link's own included, with its marks. */
const charMarks = (tokens: readonly InlineToken[]): { c: string; marks: readonly Mark[] }[] =>
  tokens.flatMap((t) =>
    t.t === "link"
      ? charMarks(t.children)
      : t.t === "text"
        ? Array.from(t.text, (c) => ({ c, marks: t.marks }))
        : [],
  );

/**
 * The marks a link prints outside its brackets: a tag's when every character has it, a delimited mark's when every
 * character from the first word to the last has it, since the brackets' edge spaces are a span's edge inside.
 */
function shared(tokens: readonly InlineToken[]): Mark[] {
  const chars = charMarks(tokens);
  const first = chars.findIndex((x) => !/\s/u.test(x.c));
  const last = chars.findLastIndex((x) => !/\s/u.test(x.c));
  return MARK_ORDER.filter((m) => {
    const span = DELIMITED.includes(m) ? chars.slice(first, last + 1) : chars;
    return first >= 0 && span.every((x) => x.marks.includes(m));
  });
}

function itemsOf(tokens: readonly InlineToken[], drop: readonly Mark[], face?: FaceOf): Item[] {
  const out: Item[] = [];
  for (const t of tokens) {
    if (t.t === "text") {
      const words = face === undefined ? "" : face(t.look, t.text);
      for (const piece of t.text.split(/(\s+)/u))
        if (piece !== "")
          out.push({
            text: piece,
            raw: escapeAll(piece),
            free: false,
            marks: without(t.marks, drop),
            face: words,
          });
    } else if (t.t === "link") {
      const outer = without(shared(t.children), drop);
      const inner = renderMarked(t.children, [...drop, ...outer], face);
      out.push({
        text: null,
        raw: `[${inner}](${linkTarget(t.target)})`,
        free: false,
        marks: outer,
        face: "",
      });
    } else if (t.t === "tab" && face !== undefined) {
      const tab = {
        face: face(t.look),
        highlight: (t.look?.highlight ?? "none").toLowerCase(),
        u: (t.marks ?? []).includes("u") && !drop.includes("u"),
      };
      out.push({ text: null, raw: "⇥", free: true, marks: [], face: "", tab });
    } else if (t.t === "atom" && FACED.has(t.atom) && face !== undefined) {
      const raw = atomText(t.token);
      out.push({ text: null, raw, free: true, marks: [], face: face(t.look), faced: true });
    } else {
      const raw = t.t === "tab" ? "⇥" : t.t === "line_break" ? "↵" : atomText(t.token);
      out.push({ text: null, raw, free: true, marks: [], face: "" });
    }
  }
  return out;
}

/**
 * A free item, or a space with no face of its own, prints inside the face span around it, so the span does not close
 * and reopen around it. A space with a face of its own shows it like any word, and so does a tab whose highlight the
 * face around it would not show.
 */
function carryFaces(list: Item[]): void {
  const loose = (it: Item | undefined): boolean =>
    it === undefined || (it.free && it.faced !== true) || (isWhite(it) && it.face === "");
  const near = (i: number, step: 1 | -1): string => {
    for (let k = i + step; k >= 0 && k < list.length; k += step)
      if (!loose(list[k])) return list[k]?.face ?? "";
    return "";
  };
  const faces = list.map((it, i) => {
    if (!loose(it)) return it.face;
    const around = near(i, -1) === near(i, 1) ? near(i, -1) : "";
    return it.tab === undefined || highlightIn(around) === it.tab.highlight ? around : it.tab.face;
  });
  list.forEach((it, i) => {
    it.face = faces[i] ?? "";
  });
}

/** Runs of items that print in one face span, in order. */
function faceRuns(list: readonly Item[]): Item[][] {
  const out: Item[][] = [];
  for (const it of list) {
    const last = out.at(-1);
    if (last !== undefined && last[0]?.face === it.face) last.push(it);
    else out.push([it]);
  }
  return out;
}

/** The marks of the nearest item on one side that is neither free nor whitespace, or null at the edge. */
function neighbour(list: readonly Item[], i: number, step: 1 | -1): readonly Mark[] | null {
  for (let k = i + step; k >= 0 && k < list.length; k += step) {
    const it = list[k];
    if (it !== undefined && !it.free && !isWhite(it)) return it.marks;
  }
  return null;
}

/**
 * A free item prints inside the spans that run through it, so they do not close and reopen around it. A tab where faces
 * show is underlined as it is itself, since Word draws a tab's underline.
 */
function carryThrough(list: Item[]): void {
  list.forEach((it, i) => {
    if (!it.free) return;
    const before = neighbour(list, i, -1) ?? [];
    const after = neighbour(list, i, 1) ?? [];
    const around = before.filter((m) => after.includes(m));
    it.marks =
      it.tab === undefined
        ? around
        : MARK_ORDER.filter((m) => (m === "u" ? it.tab?.u === true : around.includes(m)));
  });
}

/**
 * Takes each delimited mark off the whitespace that starts or ends one of its spans. Where faces show (the folder), a
 * span of only spaces keeps it, which then prints as a tag.
 */
function trimSpans(list: Item[], faced: boolean): void {
  for (const m of DELIMITED) {
    let i = 0;
    while (i < list.length) {
      let j = i;
      while (list[j]?.marks.includes(m) ?? false) j++;
      if (faced && j > i && list.slice(i, j).every(isWhite)) {
        i = Math.max(j, i + 1);
        continue;
      }
      for (let k = i; k < j && isWhite(list[k]); k++) unmark(list[k], m);
      for (let k = j - 1; k > i && isWhite(list[k]); k--) unmark(list[k], m);
      i = Math.max(j, i + 1);
    }
  }
}

function unmark(it: Item | undefined, m: Mark): void {
  if (it !== undefined) it.marks = it.marks.filter((x) => x !== m);
}

/** Where the run of mark m that covers item i ends: a longer run opens first, so it closes last. */
function runEnd(list: readonly Item[], i: number, m: Mark): number {
  let j = i;
  while (list[j]?.marks.includes(m) ?? false) j++;
  return j;
}

/** The items as nested spans: a mark that ends closes every mark opened after it, which then reopen. */
function emit(list: readonly Item[], open: Readonly<Record<Mark, string>>): string {
  const stack: Mark[] = [];
  let out = "";
  list.forEach((it, i) => {
    while (stack.some((m) => !it.marks.includes(m))) out += closer(open[stack.pop() as Mark]);
    const opening = it.marks
      .filter((m) => !stack.includes(m))
      .sort(
        (a, b) =>
          runEnd(list, i, b) - runEnd(list, i, a) || MARK_ORDER.indexOf(a) - MARK_ORDER.indexOf(b),
      );
    for (const m of opening) {
      stack.push(m);
      out += open[m];
    }
    out += it.raw;
  });
  while (stack.length > 0) out += closer(open[stack.pop() as Mark]);
  return out;
}

/** The words of tokens that are text alone, with no mark or face to print; null for any others. */
function plainWords(tokens: readonly InlineToken[], drop: readonly Mark[], face?: FaceOf): string | null {
  let words = "";
  for (const t of tokens) {
    if (t.t !== "text" || without(t.marks, drop).length > 0) return null;
    if (face !== undefined && face(t.look, t.text) !== "") return null;
    words += t.text;
  }
  return words;
}

/**
 * Tokens with marks in Markdown's forms, or in tags where Markdown's runs read otherwise: the tags, which pair by
 * name alone, say what the line means.
 */
export function renderMarked(
  tokens: readonly InlineToken[],
  drop: readonly Mark[],
  face?: FaceOf,
): string {
  const words = plainWords(tokens, drop, face);
  if (words !== null) return escapeAll(words);
  const list = itemsOf(tokens, drop, face);
  carryThrough(list);
  carryFaces(list);
  const runs = faceRuns(list);
  for (const run of runs) trimSpans(run, face !== undefined);
  const print = (open: Readonly<Record<Mark, string>>): string =>
    runs
      .map((run) => {
        const inner = emit(run, open);
        const words = run[0]?.face ?? "";
        return words === "" ? inner : `[${inner}]{${words}}`;
      })
      .join("");
  const markdown = print(MARKDOWN);
  const tagged = print(TAGGED);
  if (markdown === tagged) return markdown;
  const read = (text: string): string =>
    JSON.stringify(parseInline(text, face !== undefined).tokens);
  return read(markdown) === read(tagged) ? markdown : tagged;
}
