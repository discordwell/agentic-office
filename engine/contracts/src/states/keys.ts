// The keys of a table whose cells' colours go with their words: cells elsewhere in the file, a key under it or another
// table of the same states, that give the words they share with it the same colours. Each word of a key counts as one
// more row, so a state no row of the table has still has its colour.
import { isFigure, type StateCell } from "./words.ts";

/** A cell outside a table that shows a word's look, and where it stands. */
export interface KeyCell<At> {
  readonly cell: StateCell;
  readonly at: At;
}
export interface KeyRow<At> {
  readonly cells: readonly (StateCell | null)[];
  /** The table's column its word stands in. */
  readonly column: number;
  readonly at: At;
}
type Rows = readonly (readonly (StateCell | null)[])[];
type Part = "fill" | "ink";

const PART = /\s*[:=]|\s[–—-]\s/u;

/** The words of a key up to what it says of them: "Late" of "Late: act today" or "Late = over a week". */
export const keyText = (text: string): string => text.split(PART)[0] ?? "";

/** What a key says of its words, up to its first stop: "late" of "Red: late, call them"; "" for one that says nothing. */
export const keyMeaning = (text: string): string => (text.split(PART)[1] ?? "").split(/[,;.](?:\s|$)/u)[0]?.trim() ?? "";

/** Each word's one look among the cells; null where a word has two. */
function looksIn(cells: readonly StateCell[], part: Part): Map<string, string> | null {
  const out = new Map<string, string>();
  for (const x of cells) {
    if (x.word === "" || isFigure(x.word)) continue;
    if ((out.get(x.word) ?? x[part]) !== x[part]) return null;
    out.set(x.word, x[part]);
  }
  return out;
}

const coloured = (looks: ReadonlyMap<string, string>): boolean =>
  new Set([...looks.values()].filter((v) => v !== "")).size > 1;

/** Whether a key colours the words it shares with a column as the column does, one of them at least in a colour. */
function agrees(key: ReadonlyMap<string, string>, own: ReadonlyMap<string, string>): boolean {
  const shared = [...key].filter(([word]) => own.has(word));
  return shared.some(([, look]) => look !== "") && shared.every(([word, look]) => own.get(word) === look);
}

/** The groups of cells that could be a key: two words at least each in a colour of their own, no word in two. */
export const keysAmong = <At>(groups: readonly (readonly KeyCell<At>[])[]): (readonly KeyCell<At>[])[] =>
  groups.filter((g) =>
    (["fill", "ink"] as const).some((part) => {
      const looks = looksIn(g.map((x) => x.cell), part);
      return looks !== null && coloured(looks);
    }),
  );

/** The rows the keys add to a table's body rows `cells`; in rows wholly in one colour a key's colours each cell. */
export function keyRows<At>(cells: Rows, keys: readonly (readonly KeyCell<At>[])[]): KeyRow<At>[] {
  if (keys.length === 0) return [];
  const places = [...Array(Math.max(0, ...cells.map((r) => r.length))).keys()];
  return places.flatMap((k) => {
    const column = cells.flatMap((r) => r[k] ?? []);
    const part = (["fill", "ink"] as const).find((p) => column.some((x) => x[p] !== ""));
    const theirs = part === undefined ? null : looksIn(column, part);
    if (part === undefined || theirs === null) return [];
    const agreed = keys.filter((key) => {
      const looks = looksIn(key.map((x) => x.cell), part);
      return looks !== null && coloured(looks) && agrees(looks, theirs);
    });
    if (agreed.length === 0) return [];
    // A key of words in colours gives no fill: a grey one behind them all is the key's own.
    const wide = places.filter((c) => part === "fill" && cells.every((r) => r[c]?.fill === r[k]?.fill));
    const seen = new Map<string, string>();
    return agreed.flatMap((key) =>
      key.flatMap(({ cell, at }): KeyRow<At>[] => {
        const had = seen.get(cell.word);
        if (cell.word === "" || isFigure(cell.word) || (had !== undefined && had !== cell[part])) return [];
        seen.set(cell.word, cell[part]);
        const own = part === "fill" ? cell : { ...cell, fill: column[0]?.fill ?? "" };
        const beside = (c: number): StateCell | null => {
          const like = wide.includes(c) ? (cells[0]?.[c] ?? null) : null;
          return like === null ? null : { ...like, word: "", fill: cell.fill };
        };
        return [{ cells: places.map((c) => (c === k ? own : beside(c))), column: k, at }];
      }),
    );
  });
}
