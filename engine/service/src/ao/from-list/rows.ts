// A list's text cut into rows of values: at commas, semicolons, tabs or bars, whichever its rows agree on, with
// quotes round a value that holds one, a line break or a quote written twice (RFC 4180, and what Excel takes beside it).

export const SEPARATORS = { comma: ",", semicolon: ";", tab: "\t", bar: "|" } as const;
export type Separator = keyof typeof SEPARATORS;

export interface ListRows {
  readonly rows: readonly (readonly string[])[];
  readonly separator: Separator;
  /** The rows, from 0, where a quote opens that nothing closes: it is read as a mark of the value. */
  readonly unclosed: readonly number[];
}

/** A quote that opens and is never closed, by its place in the text and the row it stands in. */
interface Open {
  readonly at: number;
  readonly row: number;
}

/** The text cut at `mark`; the quotes in `marks` are marks of their values. */
function cut(text: string, mark: string, marks: ReadonlySet<number>, most: number): { readonly rows: string[][]; readonly open: Open | null } {
  const rows: string[][] = [];
  const stop = new RegExp(`[${mark === "|" ? "\\|" : mark}\\n\\r]`, "gu");
  const next = (from: number): number => {
    stop.lastIndex = from;
    return stop.exec(text)?.index ?? text.length;
  };
  let row: string[] = [];
  for (let p = 0; p <= text.length && rows.length < most;) {
    let [value, from] = ["", p];
    if (text[p] === '"' && !marks.has(p)) {
      for (let q = p + 1; ;) {
        const end = text.indexOf('"', q);
        if (end < 0) return { rows, open: { at: p, row: rows.length } };
        value += text.slice(q, end);
        q = end + 2;
        if (text[end + 1] === '"') value += '"';
        else {
          from = end + 1;
          break;
        }
      }
    }
    const end = next(from);
    row.push(value + text.slice(from, end));
    p = end + 1;
    if (text[end] === mark) continue;
    if (text[end] === "\r" && text[end + 1] === "\n") p++;
    rows.push(row);
    row = [];
    if (p >= text.length) break;
  }
  return { rows, open: null };
}

const LOOKED = 200;

/** How well the first rows agree on being cut at `mark`: most rows of one width, the first among them, and wide. */
function fit(text: string, mark: string): readonly [number, number] {
  const widths = cut(text, mark, new Set(), LOOKED).rows.filter((r) => r.some((v) => v.trim() !== "")).map((r) => r.length);
  const often = new Map<number, number>();
  for (const w of widths) often.set(w, (often.get(w) ?? 0) + 1);
  const [width = 1, times = 0] = [...often].filter(([w]) => w > 1).sort((a, b) => b[1] - a[1] || b[0] - a[0])[0] ?? [];
  return width === 1 ? [0, 0] : [times / widths.length + (widths[0] === width ? 0.5 : 0), width];
}

/** The separator the rows agree on; `usual` where they agree on none, a list of one column. */
function separatorOf(text: string, usual: Separator): Separator {
  const names: readonly Separator[] = [usual, ...(Object.keys(SEPARATORS) as Separator[]).filter((s) => s !== usual)];
  let [best, share, wide]: [Separator, number, number] = [usual, 0, 0];
  for (const name of names) {
    const [s, w] = fit(text, SEPARATORS[name]);
    if (s > share + 0.05 || (s > share - 0.05 && w > wide)) [best, share, wide] = [name, s, w];
  }
  return best;
}

/** Excel's own first line of some lists: "sep=;". */
const SEP_LINE = /^sep=([,;\t|])(?:\r\n|\r|\n|$)/iu;
const nameOf = (mark: string | undefined): Separator | undefined =>
  (Object.keys(SEPARATORS) as Separator[]).find((k) => SEPARATORS[k] === mark);

/** The rows of a list, cut at `asked` where a person says so. A blank line is a row with no values; the last are none. */
export function listRows(source: string, asked: Separator | null, usual: Separator): ListRows {
  const line = SEP_LINE.exec(source);
  const text = source.slice(line?.[0].length ?? 0);
  const separator = asked ?? nameOf(line?.[1]) ?? separatorOf(text, usual);
  const marks = new Set<number>();
  const unclosed: number[] = [];
  let read = cut(text, SEPARATORS[separator], marks, Infinity);
  while (read.open !== null) {
    marks.add(read.open.at);
    unclosed.push(read.open.row);
    read = cut(text, SEPARATORS[separator], marks, Infinity);
  }
  const rows = read.rows;
  while (rows.length > 0 && rows.at(-1)?.every((v) => v.trim() === "") === true) rows.pop();
  return { rows, separator, unclosed };
}
