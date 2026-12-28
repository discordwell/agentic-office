// A table whose first row is not marked as its header where the same work marked the others', or put it into a deck
// whose tables all have theirs marked: a screen reader reads its figures out without their headings.
import { listed, type Finding } from "@agentic-office/service/ao/check";
import type { DeckLook } from "@agentic-office/service/ao/found";
import { oldOf } from "./deck-table-turns.ts";
import { quoted, slidesOf } from "@agentic-office/service/ao/found";
import { nameOf, tablesOf, type TableRead } from "./table-read.ts";

const isMarked = (t: TableRead): boolean => t.piece.table?.flags.firstRow === true;
/** Whether its first column alone is marked, as of a list of what each thing is, "When | On 21 June". */
const isSideways = (t: TableRead): boolean => !isMarked(t) && t.piece.table?.flags.firstCol === true;

/** A value and no heading: figures, with what stands before or after them. */
const FIGURE = /^[^\p{L}]*\d[^\p{L}]*$/u;
/** Whether the first row is one cell over several columns, whose own names stand below it. */
const isCaption = (t: TableRead): boolean => t.rows[0]?.words.filter((w) => w.trim() !== "").length === 1 && t.piece.table?.rows[0]?.cells.some((c) => c.hMerge) === true;
/** Whether the first row reads as headings: words, none of them a value, over rows that are not all the same. */
const isHeaded = (t: TableRead): boolean => {
  const [first, ...rest] = t.rows;
  const words = first?.words.filter((w) => w.trim() !== "") ?? [];
  return rest.length > 0 && words.length > 0 && !isCaption(t) && !words.some((w) => FIGURE.test(w)) && rest.some((r) => r.words.some((w) => FIGURE.test(w)));
};

export function headsUnmarked({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const tables = tablesOf(now.deck);
  const bare = tables.filter((t) => !isMarked(t) && !isSideways(t) && isHeaded(t));
  const marked = tables.filter(isMarked);
  if (bare.length === 0 || marked.length === 0) return [];
  const before = oldOf(was, now);
  const got = marked.filter((t) => {
    const old = before(t);
    return old !== null && !isMarked(old);
  });
  const olds = tablesOf(was.deck);
  const all = olds.length > 1 && olds.every(isMarked);
  const left = bare.filter((t) => (before(t) === null ? got.length > 0 || all : got.length > 0));
  if (left.length === 0) return [];
  const [one, names] = [left.length === 1, left.map((t) => quoted(nameOf(t).replace(/\s+/gu, " ").trim(), 32))];
  const others = got.length > 0 ? `where ${got.length === 1 ? "another" : `${got.length} others`} got ${got.length === 1 ? "its" : "theirs"} in this work` : "where the deck's others have theirs";
  return [
    {
      key: `heads unmarked ${names.join("|")}`,
      at: slidesOf(left.map((t) => ({ slide: t.slide, key: "" }))),
      seen: `the ${one ? "table" : "tables"} ${listed(names)} ${one ? "has" : "have"} no header row marked, ${others}: a screen reader reads ${one ? "its" : "their"} figures without their headings`,
      fix: `Mark ${one ? "it" : "each"} (python-pptx: table.first_row = True), and look at the slide after, as a table's style may draw a marked row otherwise`,
      rank: 2,
    },
  ];
}
