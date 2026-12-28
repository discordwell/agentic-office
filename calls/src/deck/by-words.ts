// Edits of a deck by words, `{ find, text }`: the one place where they stand, by the finder of Word files, in a point, a
// title, a cell, the notes, a chart's names, or what a master draws on many slides; and each line with its other words.
import type { InlineToken } from "@agentic-office/contracts";
import { markedText, tokensMatchText } from "@agentic-office/contracts/marks";
import { wordsAt } from "@agentic-office/service/ao/deck";
import type { LineBase, Refusal } from "../types.ts";
import { overlap, replacedIn, shownIn, textWith, type Passage, type Replaced, type Stands } from "../words.ts";
import type { Laid } from "./lines.ts";
import { wordsStart } from "./masters.ts";
import { asTyped } from "./reworded.ts";
import type { DeckEdit, DeckFindEdit, DeckMasterLine } from "./types.ts";

/** A line that words are sought in: one of a slide, or what a master or a layout draws. */
interface Sought extends LineBase {
  readonly stands: readonly Stands[];
}

const NAME = /^(title|[a-z ]*axis title|label "(?:.*)" \d+): ?/u;
/** Where the names in a line of a chart stand: its title, an axis', each category, a series'. */
function namesIn(text: string): Stands[] {
  const of = (from: number, to: number): Stands[] => (to > from ? [{ from, to, signs: "bare" }] : []);
  const head = NAME.exec(text)?.[0];
  if (head !== undefined) return of(head.length, text.length);
  const series = /^series "(.*)": /u.exec(text)?.[1];
  if (series !== undefined) return of('series "'.length, 'series "'.length + series.length);
  const list = /^categories: /u.exec(text)?.[0];
  if (list === undefined) return [];
  let at = list.length;
  return text.slice(at).split(/(?<!\\) · /u).flatMap((name) => {
    const own = of(at, at + name.length);
    at += name.length + " · ".length;
    return own;
  });
}

/** Where the paragraphs of a cell stand, or those of a row's cells. */
function parted(text: string, from: number, to: number, by: RegExp): (readonly [number, number])[] {
  const out: (readonly [number, number])[] = [];
  let at = from;
  for (const m of text.slice(from, to).matchAll(by)) {
    out.push([at, from + m.index]);
    at = from + m.index + m[0].length;
  }
  return [...out, [at, to]];
}
const inCell = (text: string, from: number, to: number): Stands[] => parted(text, from, to, / ¶ /gu).flatMap(([a, b]): Stands[] => (b > a ? [{ from: a, to: b, signs: "deck" }] : []));

function standsIn({ kind, text, mark, words, cells }: Laid): Stands[] {
  if (kind === "paragraph") return [{ from: mark.length, to: text.length, signs: "deck" }];
  if (kind === "chart") return namesIn(text);
  // The words of joined cells show in the first of them.
  if (kind === "row") return parted(text, 2, text.length - 2, / \| /gu).flatMap(([from, to], k) => (cells?.[k]?.joinedTo === undefined ? inCell(text, from, to) : []));
  const at = kind === "box" && words !== null ? wordsAt(text) : -1;
  return at < 0 ? [] : [{ from: at + 2, to: text.length, signs: "deck" }];
}

/** Where the words of a line stand that an edit gives as `read` does: after its bullet or its number. */
const typedStands = (text: string): Stands[] => [{ from: /^ *(?:[^\p{L}\p{N}\s"'(]{1,2}|\w{1,3}[.)]) (?=\S)/u.exec(text)?.[0].length ?? 0, to: text.length, signs: "deck" }];

/** A line's words with others in them, in the deck's notation. */
function written(line: LineBase): (tokens: readonly InlineToken[], stretch: Stands) => string {
  return (tokens, { signs }) => {
    if (signs === "bare") return line.text.startsWith("categories: ") ? tokensMatchText(tokens).replaceAll(/(?<!\\) · /gu, " \\· ") : tokensMatchText(tokens);
    const words = asTyped(markedText(tokens, []));
    return line.text.startsWith("| ") ? words.replace(/(?<!\\)\|/gu, "\\|") : words;
  };
}

export const isByWords = (e: DeckEdit): e is DeckFindEdit => typeof e === "object" && e !== null && "find" in e && typeof e.find === "string" && typeof e.text === "string";

export interface ByWords {
  /** Each edit by words as one of its line, the first of those that are of one line for all of them. */
  readonly edits: ReadonlyMap<number, DeckEdit>;
  /** All edits of a line, by the first. */
  readonly together: ReadonlyMap<number, readonly number[]>;
  readonly refused: readonly Refusal[];
}
const PARTS: ReadonlySet<string> = new Set(["slide", "notes"]);

/** The edits by words among these as edits of the lines that hold the words, or why one cannot be made. */
export function byWords(lines: readonly Laid[], masters: readonly DeckMasterLine[], edits: readonly (readonly [number, DeckEdit])[]): ByWords {
  const refused: Refusal[] = [];
  const asks = edits.flatMap(([edit, e]) => (isByWords(e) ? [[edit, e] as const] : []));
  if (asks.length === 0) return { edits: new Map(), together: new Map(), refused };
  const drawn = masters.map((m): Sought => ({ line: m.line, part: "master", text: m.text, stands: m.words === null ? [] : [{ from: wordsStart(m.text), to: m.text.length, signs: "bare" }] }));
  const all = [...lines.map((l): Sought => ({ line: l.line, part: l.part, text: l.text, stands: standsIn(l) })), ...drawn];
  const passages = all.flatMap((line) => line.stands.map((stretch): Passage<Sought> => ({ line, stretch, shown: shownIn(line.text, stretch) })));
  const of = new Map<Sought, Replaced<Sought>[]>();
  for (const [edit, { find, text, part }] of asks) {
    if (part !== undefined && !PARTS.has(part)) {
      refused.push({ edit, code: "part_unknown", said: `A deck has no part "${part}": it is one of ${[...PARTS].join(", ")}.` });
      continue;
    }
    const asked = { find, text, ...(part === undefined ? {} : { part }) };
    const r = replacedIn(passages.filter((p) => part === undefined || p.line.part === part), edit, asked, typedStands);
    if ("code" in r) {
      refused.push({ edit, ...r });
      continue;
    }
    const { line } = r.hit.passage;
    const had = of.get(line) ?? [];
    if (had.some((x) => overlap(x, r))) refused.push({ edit, code: "words_named_twice", said: `Another edit changes the words "${find}" already.` });
    else of.set(line, [...had, r]);
  }
  const made = [...of].map(([line, some]) => ({ first: some[0]?.edit ?? 0, edits: some.map((r) => r.edit), as: { line: line.line, text: textWith(line, some, written(line)) } }));
  return { edits: new Map(made.map((m) => [m.first, m.as])), together: new Map(made.map((m) => [m.first, m.edits])), refused };
}
