// An edit by words: the one place of a file where they stand, and the text of its line with others there. They are sought
// as a reader sees them, through bold and links, a field by what it shows, straight quotes for curly ones; the new words
// take the look of those they replace, and a word that both have stays as it is.
import type { InlineToken } from "@agentic-office/contracts";
import { closestMiss, foldMap, sourceSpanOf } from "@agentic-office/contracts/fold";
import { faceWords, LABEL_HEAD, parseInline, renderMarked, sliceTokens, tokensMatchText } from "@agentic-office/contracts/marks";
import { longerQuote, wordRegions } from "@agentic-office/service/core";
import { stretchesOf, type Stretch } from "@agentic-office/service/folder";
import type { Laid, Layout } from "./layout.ts";
import type { FindEdit, LineBase, Refusal } from "./types.ts";

/** One paragraph of a line: its place in the line's text, and its words as a reader sees them. */
interface Passage {
  readonly line: Laid;
  readonly stretch: Stretch;
  readonly shown: string;
}
interface Span {
  readonly from: number;
  readonly to: number;
}
/** Words found: where they stand among the passage's own characters, its tokens' match text. */
interface Hit extends Span {
  readonly passage: Passage;
  /** Where they stand in the words as sought: those shown, or the match text. */
  readonly seen: Span;
}
/** New words for a span of a passage's match text. */
interface Region extends Span {
  readonly news: readonly InlineToken[];
}
/** What an edit by words makes of its line. */
export interface Replaced {
  readonly edit: number;
  readonly passage: Passage;
  readonly span: Span;
  readonly regions: readonly Region[];
}
type Why = Omit<Refusal, "edit">;

/** A line is shown whole up to so many characters where a refusal names it. */
const NAMED = 90;
/** So many lines are named in a refusal's sentence, and as the nearest. */
const FEW = 3;
const LETTER = /[\p{L}\p{N}]/u;
const WORDS = /[\p{L}\p{N}]+/gu;
/** Signs of the notation; words that have none are what they show. */
const MARKUP = /[\\*~[<⟦⍽¶{]/u;
const FIELD = /^⟦field [^:⟧]*: "(.*)"⟧$/su;

const tokensOf = ({ line, stretch: { from, to, boxed } }: Omit<Passage, "shown">): readonly InlineToken[] => {
  const text = line.text.slice(from, to);
  return boxed === true ? [{ t: "text", text, marks: [] }] : parseInline(text, true).tokens;
};
/** What a reader sees of an object among words: a field's result, and nothing of any other. */
const seenOf = (token: string): string => FIELD.exec(token)?.[1] ?? "";
const flat = (tokens: readonly InlineToken[]): InlineToken[] => tokens.flatMap((t) => (t.t === "link" ? flat(t.children) : [t]));

/** For each character of the words a reader sees, the span of the match text it is of: a whole object's for a field's. */
function seenAt(tokens: readonly InlineToken[]): { readonly shown: string; readonly at: readonly (Span & { readonly field: boolean })[] } {
  let shown = "";
  let from = 0;
  const at: (Span & { readonly field: boolean })[] = [];
  for (const t of flat(tokens)) {
    const own = tokensMatchText([t]);
    const seen = t.t === "atom" ? seenOf(t.token) : own;
    for (let k = 0; k < seen.length; k++)
      at.push(t.t === "atom" ? { from, to: from + own.length, field: true } : { from: from + k, to: from + k + 1, field: false });
    shown += seen;
    from += own.length;
  }
  return { shown, at };
}

const PASSAGES = new WeakMap<Layout, readonly Passage[]>();
function passagesOf(layout: Layout): readonly Passage[] {
  const had = PASSAGES.get(layout);
  if (had !== undefined) return had;
  const all = layout.lines.flatMap((line) =>
    stretchesOf(line.text, line.part === "header" || line.part === "footer").map((stretch): Passage => {
      const text = line.text.slice(stretch.from, stretch.to);
      const shown = stretch.boxed === true || !MARKUP.test(text) ? text : seenAt(tokensOf({ line, stretch })).shown;
      return { line, stretch, shown };
    }),
  );
  PASSAGES.set(layout, all);
  return all;
}

/** Where `sought`, folded, stands in a text, and whether as whole words. */
function standsIn(text: string, sought: string): (Span & { readonly whole: boolean })[] {
  if (/^[ -~]*$/u.test(text) && !text.includes(sought)) return [];
  const map = foldMap(text);
  const out: (Span & { readonly whole: boolean })[] = [];
  for (let i = map.folded.indexOf(sought); i >= 0; i = map.folded.indexOf(sought, i + sought.length)) {
    const inWord = (a: number): boolean => LETTER.test(map.folded[a - 1] ?? "") && LETTER.test(map.folded[a] ?? "");
    out.push({ ...sourceSpanOf(map, text, i, i + sought.length), whole: !inWord(i) && !inWord(i + sought.length) });
  }
  return out;
}

/** Every place that holds the words, whole ones where there are any: "rent" is no part of "current" beside itself. */
function hitsOf(passages: readonly Passage[], words: string): Hit[] {
  const sought = foldMap(words).folded;
  if (sought === "") return [];
  // Words that name an object are sought where its token stands, and all others in what a reader sees.
  const named = sought.includes("⟦");
  const hits = passages.flatMap((passage) => {
    const stands = standsIn(named ? tokensMatchText(tokensOf(passage)) : passage.shown, sought);
    if (stands.length === 0) return [];
    const tokens = tokensOf(passage);
    const { at } = seenAt(tokens);
    return stands.flatMap(({ from, to, whole }) => {
      const seen = { from, to };
      if (!named) return [{ whole, hit: { passage, seen, from: at[from]?.from ?? 0, to: at[to - 1]?.to ?? 0 } }];
      // A part of a token is no words.
      return tokensMatchText(sliceTokens(tokens, from, to)).length === to - from ? [{ whole, hit: { passage, seen, ...seen } }] : [];
    });
  });
  const whole = hits.filter((h) => h.whole);
  return (whole.length > 0 ? whole : hits).map((h) => h.hit);
}

const typed = (words: string): string => words.replace(/\r\n?|\n/gu, "↵").replaceAll("\t", "⇥");
const quoted = (words: string): string => `"${words.length > NAMED ? `${words.slice(0, NAMED).trimEnd()}…` : words}"`;
const based = ({ line, part, text }: Laid): LineBase => ({ line, part, text });
const inPart = (part: string | undefined): string => (part === undefined ? "" : ` of the part "${part}"`);

/** The words' one place, or why they have none. */
function placeOf(passages: readonly Passage[], { find, part }: FindEdit): Hit | Why {
  const forms = [typed(find), tokensMatchText(parseInline(typed(find), true).tokens)];
  const hits = forms.map((words) => hitsOf(passages, words)).find((some) => some.length > 0) ?? [];
  const [only, more] = hits;
  if (only === undefined) return notFound(passages, find, part);
  if (more === undefined) return only;
  const lines = [...new Set(hits.map((h) => h.passage.line))];
  const once = (quote: string): boolean => hitsOf(passages, quote).length === 1;
  const longer = hits.slice(0, FEW).flatMap(({ passage, seen }) => {
    const quote = longerQuote(passage.shown, seen, once);
    return quote === undefined ? [] : [`"${quote}" in ${passage.line.line}`];
  });
  const instead =
    longer.length > 0
      ? `Give more of the words round those you mean, as ${longer.join(", or ")}.`
      : "Name the line you mean and give its whole text: { line, text }.";
  const where = lines.length === 1 ? `${hits.length} times in the line ${lines[0]?.line}` : `in ${hits.length} places, in ${lines.length} lines`;
  return { code: "words_in_places", said: `The words ${quoted(find)} stand ${where}${inPart(part)}. ${instead}`, lines: lines.map(based) };
}

/** A text's words in small letters, and each two that stand side by side. */
function wordsAndPairs(text: string): Set<string> {
  const words = foldMap(text).folded.toLowerCase().match(WORDS) ?? [];
  return new Set([...words, ...words.slice(1).map((w, k) => `${words[k]} ${w}`)]);
}

/** `some` of a text's words, with the rest of the word at either end. */
function wholeWords(text: string, some: string): string {
  let from = text.indexOf(some);
  let to = from + some.length;
  while (LETTER.test(text[from - 1] ?? "")) from--;
  while (LETTER.test(text[to] ?? "")) to++;
  return text.slice(from, to);
}

/** The lines that hold most of the words sought, side by side as they are there, and what the nearest says in their place. */
function notFound(passages: readonly Passage[], find: string, part: string | undefined): Why {
  const sought = [...wordsAndPairs(find)];
  const letters = (words: readonly string[]): number => words.reduce((n, w) => n + w.length, 0);
  const near = passages
    .map((passage) => {
      const has = wordsAndPairs(passage.shown);
      return { passage, held: letters(sought.filter((w) => has.has(w))) };
    })
    .filter(({ held }) => held > 0 && held * 4 >= letters(sought))
    .sort((a, b) => b.held - a.held || a.passage.shown.length - b.passage.shown.length)
    .filter(({ held }, _, all) => held * 2 >= (all[0]?.held ?? 0))
    .slice(0, FEW);
  const lines = [...new Set(near.map((n) => n.passage.line))];
  const [first] = near;
  const said = `No line${inPart(part)} holds the words ${quoted(find)}.`;
  if (first === undefined) return { code: "words_not_found", said, lines: [] };
  const { shown, line } = first.passage;
  const there = shown.length > NAMED ? wholeWords(shown, closestMiss(shown, find)?.text ?? shown) : shown;
  return { code: "words_not_found", said: `${said} The nearest are in the line ${line.line}: ${quoted(there)}.`, lines: lines.map(based) };
}

const ofPart = (all: readonly Passage[], part: string | undefined): readonly Passage[] => (part === undefined ? all : all.filter((p) => p.line.part === part));

/** The edit's words found and the new ones in their place, or why it cannot be made. */
export function replacedBy(layout: Layout, edit: number, asked: FindEdit): Replaced | Why {
  if (asked.find.trim() === "") return { code: "text_empty", said: "There are no words to find." };
  if (/[\r\n]/u.test(asked.text))
    return { code: "text_unread", said: "The words that others give way to are of one line: name the line and give its text to add lines after it." };
  const hit = placeOf(ofPart(passagesOf(layout), asked.part), asked);
  if ("code" in hit) return hit;
  const { passage } = hit;
  const tokens = tokensOf(passage);
  const news = parseInline(typed(asked.text), true).tokens;
  const span = { from: hit.from, to: hit.to };
  const bare = news.every((t) => t.t !== "link" && t.t !== "atom" && !(t.t === "text" && (t.marks.length > 0 || t.look !== undefined)));
  // Words given with a look of their own go in whole, for the words of both may be the same.
  if (!bare || asked.find.includes("⟦")) return { edit, passage, span, regions: [{ ...span, news }] };
  const { shown, at } = seenAt(tokens);
  const { from, to } = hit.seen;
  const regions: Region[] = [];
  for (const r of wordRegions(shown.slice(from, to), from, tokensMatchText(news), true)) {
    const over = at.slice(r.from, r.to);
    if (over.some((x) => x.field)) {
      const words = shown.slice(r.from, r.to);
      return { code: "words_in_field", said: `In the line ${passage.line.line} a field shows ${quoted(words)}, which Word works out anew: give the line's whole text, { line, text }, with other words in the field's place.` };
    }
    const start = over[0]?.from ?? at[r.from - 1]?.to ?? 0;
    const end = over.at(-1)?.to ?? start;
    // An object among the words that the edit did not name, as a note's mark, stays, after the new ones.
    const kept = sliceTokens(tokens, start, end).flatMap((t) => flat([t]).filter((x) => x.t === "atom"));
    const given = r.at ?? 0;
    regions.push({ from: start, to: end, news: [...sliceTokens(news, given, given + r.text.length), ...kept] });
  }
  return { edit, passage, span, regions };
}

/** Whether two edits by words are of words that overlap. */
export const overlap = (a: Replaced, b: Replaced): boolean =>
  a.passage === b.passage && a.span.from < b.span.to && b.span.from < a.span.to;

/** `tokens` with the region's new words in its place, each as the words it replaces look, or those before it. */
function put(tokens: readonly InlineToken[], { from, to, news }: Region): InlineToken[] {
  const like = from < to ? from : Math.max(0, from - 1);
  let at = 0;
  const walk = (list: readonly InlineToken[]): InlineToken[] =>
    list.flatMap((t): InlineToken[] => {
      if (t.t === "link") {
        const children = walk(t.children);
        return children.length === 0 ? [] : [{ ...t, children }];
      }
      const [start, end] = [at, at + tokensMatchText([t]).length];
      at = end;
      const holds = start <= like && like < end;
      if (!holds && (end <= from || start >= to)) return [t];
      const part = (a: number, b: number): InlineToken[] => (b <= a ? [] : t.t === "text" ? [{ ...t, text: t.text.slice(a - start, b - start) }] : [t]);
      const own = (x: InlineToken): InlineToken =>
        x.t === "text" && t.t === "text" && x.marks.length === 0 && x.look === undefined ? { ...t, text: x.text } : x;
      return [...part(start, Math.min(from, end)), ...(holds ? news.map(own) : []), ...part(Math.max(to, start), end)];
    });
  return walk(tokens);
}

/** The line's text with all that these edits, each of other words of it, make of it. */
export function textWith(line: Laid, all: readonly Replaced[]): string {
  let { text } = line;
  const by = [...Map.groupBy(all, (r) => r.passage)].sort(([a], [b]) => b.stretch.from - a.stretch.from);
  for (const [passage, some] of by) {
    const regions = some.flatMap((r) => r.regions).sort((a, b) => b.from - a.from);
    const tokens = regions.reduce<readonly InlineToken[]>(put, tokensOf(passage));
    const { from, to, boxed } = passage.stretch;
    const written = boxed === true ? tokensMatchText(tokens) : renderMarked(tokens, [], (look) => (look === undefined ? "" : faceWords(look).join(" · ")));
    // New words that begin with a number are words, and no number of an item.
    const words = boxed !== true && regions.at(-1)?.from === 0 && LABEL_HEAD.test(written) ? `\\${written}` : written;
    text = `${text.slice(0, from)}${words}${text.slice(to)}`;
  }
  return text;
}
