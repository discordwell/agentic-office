// What `make` is asked by a program in no typed language, looked at once at the entrance: what is no file, no list or no
// words there, and a name that no such ask has, is said, and nothing is made of it.
import {
  among,
  date,
  file,
  flag,
  isFields,
  isList,
  isWords,
  misfit,
  needed,
  pages,
  withoutNulls,
  words,
  type Kind,
  type KindsOf,
} from "../kinds.ts";
import type { PageEdge } from "../pdf/types.ts";
import type { Refused } from "../types.ts";
import type { BookNew, CleanCopy, DeckNew, FromOld, MakeAsk, NewColumn, NewSheet, PdfBundle, PdfPaper, WordFilled, WordNew, WordOfParts, WordPart } from "./types.ts";

const list = (said: string, is: (one: unknown) => boolean): Kind => needed({ is: (x) => isList(x, is), said: `is a list of ${said}` });
const objects = <T>(said: string, holds: KindsOf<T>): Kind => ({ ...list(said, isFields), holds });
const object = <T>(said: string, holds: KindsOf<T>): Kind => ({ is: isFields, said: `is an object, as ${said}`, holds });

/** Looked at before the rest, as it says which names there are. */
const as: Kind = { is: () => true, said: "" };
const BASE = { author: words, now: date } as const;
const EDGES: Readonly<Record<PageEdge, true>> = { "top left": true, "top centre": true, "top right": true, "middle left": true, centre: true, "middle right": true, "bottom left": true, "bottom centre": true, "bottom right": true };

const PART: KindsOf<WordPart> = { file: needed(file), name: needed(words), title: flag, newPage: flag };
/** A page that is no whole number is none of the file, which is said with the paper's name. */
const someNumbers: Kind = { ...pages, is: (x) => isList(x, (one) => typeof one === "number") };
const PAPER: KindsOf<PdfPaper> = { file: needed(file), name: needed(words), pages: someNumbers, turn: among(90, 180, 270) };
const COLUMN: KindsOf<NewColumn> = { heading: needed(words), format: words, width: { is: (x) => typeof x === "number", said: "is a number of characters" } };
const SHEET: KindsOf<NewSheet> = {
  name: needed(words),
  columns: { is: (x) => isList(x, (one) => isWords(one) || isFields(one)), said: 'is a list of headings, each words or { heading, format, width }', holds: COLUMN },
  rows: list("rows, each an object by the headings or a list of values", (one) => typeof one === "object" && one !== null),
};

const FILLED: KindsOf<WordFilled> = { as, fill: needed(file), values: needed({ is: isFields, said: 'is an object with a value for the name of each place, as { Client: "Ann" }' }), ...BASE };
const OF_PARTS: KindsOf<WordOfParts> = { as, parts: objects("objects, each with a `file` and its `name`", PART), like: file, heads: among("own", "one"), pageNumbers: among("own", "through"), ...BASE };
const NEW_WORD: KindsOf<WordNew> = { as, like: file, text: { ...words, said: "is words, lines parted by \\n" }, language: words, ...BASE };
const COPY: KindsOf<CleanCopy> = { as, of: needed(file), changes: needed(among("accept", "reject", "keep")), keep: { is: (x) => isList(x, (one) => ["comments", "names", "hidden", "charts"].includes(String(one))), said: 'is a list of what stays: "comments", "names", "hidden", "charts"' }, ...BASE };
const BUNDLE: KindsOf<PdfBundle> = {
  as,
  papers: objects("objects, each with a `file` and its `name`", PAPER),
  title: words,
  contents: object<NonNullable<PdfBundle["contents"]>>('{ title: "Contents" }', { title: needed(words) }),
  numbers: object<NonNullable<PdfBundle["numbers"]>>('{ first: "Page 1" }', { first: needed(words), at: among(...Object.keys(EDGES)) }),
  ...BASE,
};
const NEW_BOOK: KindsOf<BookNew> = { as, sheets: objects("objects, each with a `name` and its `rows`", SHEET), ...BASE };
const NEW_DECK: KindsOf<DeckNew> = { as, like: file, language: words, ...BASE };
const FROM_OLD: KindsOf<FromOld> = { as, from: needed(file), convert: needed({ is: (x) => typeof x === "function", said: "is a function that gets a file and gives a new one" }) };

type As = MakeAsk["as"];
/** The names of an ask: those of the first form here whose own name it has, else those of its `as` alone. */
const BY_NAME: Readonly<Record<As, readonly (readonly [string, KindsOf<never>])[]>> = {
  word: [["fill", FILLED], ["parts", OF_PARTS], ["from", FROM_OLD]],
  workbook: [["from", FROM_OLD]],
  deck: [["from", FROM_OLD]],
  copy: [],
  pdf: [],
};
const ALONE: Readonly<Record<As, KindsOf<never>>> = { word: NEW_WORD, workbook: NEW_BOOK, deck: NEW_DECK, copy: COPY, pdf: BUNDLE };
const isAs = (x: unknown): x is As => isWords(x) && Object.hasOwn(ALONE, x);

const unread = (said: string, edit: number | null = null): Refused => ({ ok: false, refused: [{ edit, code: "ask_unread", said }] });

/** The ask without what is left out as null, or why it cannot be made. */
export function askRead(ask: unknown): { readonly ok: true; readonly ask: MakeAsk } | Refused {
  if (!isFields(ask) || !isAs(ask["as"])) return unread(`\`make\` takes an object whose \`as\` is one of ${Object.keys(ALONE).map((k) => `"${k}"`).join(", ")}.`);
  const by = BY_NAME[ask["as"]].find(([name]) => ask[name] !== undefined);
  const kinds = by?.[1] ?? ALONE[ask["as"]];
  const wrong = misfit(ask, kinds, { who: `\`make\` with \`${by === undefined ? `as: "${ask["as"]}"` : by[0]}\``, orNull: true });
  return wrong === null ? { ok: true, ask: withoutNulls(ask, kinds) as unknown as MakeAsk } : unread(wrong.said, wrong.at);
}
