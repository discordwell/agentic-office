// What the looks of a changed chart's series went by, in the receipt: with their names, or, where the chart was led on
// to new data, with their places; and the cells a chart draws where the ranges typed for it held more, the rest of whole
// columns or a heading. By the number the chart has in the saved file.
import { valueOf } from "@agentic-office/service/core/regions";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1 } from "@agentic-office/types";
import { LOOKS_SAID } from "@agentic-office/service/ao";
import { savedNumber } from "@agentic-office/service/ao/found";
import type { Sent } from "@agentic-office/service/folder/xlsx";

/** The receipt's line for each chart whose series lines gave one that stays another place: what the looks went by. */
export function chartLooks(sent: Sent): string[] {
  const calls = sent.applied.map((a) => a.result.charts);
  return calls.flatMap((facts, k) =>
    facts.flatMap((f) => {
      const n = savedNumber(calls, k, f);
      if (f.looks === undefined || n === null) return [];
      const title = f.title === null ? "" : ` "${f.title}"`;
      return [`${f.sheet} chart ${n}${title}: ${f.looks === "place" ? "its series are " : ""}${LOOKS_SAID[f.looks]}`];
    }),
  );
}

const bare = (ref: string | null): string => (ref ?? "").replace(/^.*!/u, "").replaceAll("$", "");
const listed = (words: readonly string[]): string => [words.slice(0, -1).join(", "), words.at(-1) ?? ""].filter((w) => w !== "").join(" and ");

/** The receipt's line for each chart whose ranges held more than it draws: which cells it draws, and why not the rest. */
export function chartCellsRead(sent: Sent): string[] {
  const calls = sent.applied.map((a) => a.result.charts);
  return calls.flatMap((facts, k) =>
    facts.flatMap((f) => {
      const n = savedNumber(calls, k, f);
      if (f.read === undefined || n === null) return [];
      const by = f.series[0]?.categories ?? null;
      const cells = `${listed(f.series.map((s) => bare(s.values)))}${by === null ? "" : ` by ${bare(by)}`}`;
      const names = listed(f.series.map((s) => (s.name?.startsWith('"') === false ? bare(s.name) : "")).filter((w) => w !== ""));
      const one = f.series.length === 1;
      const why = [
        ...(f.read.includes("whole") ? ["the rows of the list in the whole columns given"] : []),
        ...(f.read.includes("heading")
          ? [one ? `the heading in ${names === "" ? "the first cell" : names} is its series' name, not a point` : `the headings in ${names === "" ? "the first cells" : names} are its series' names, not points`]
          : []),
      ];
      return [`${f.sheet} chart ${n}${f.title === null ? "" : ` "${f.title}"`} draws ${cells}: ${why.join("; ")}`];
    }),
  );
}

/** The receipt's line for each chart whose bars' value labels print over each other: the cells that give them room. */
export function chartsCrowded(sent: Sent): string[] {
  const calls = sent.applied.map((a) => a.result.charts);
  return calls.flatMap((facts, k) =>
    facts.flatMap((f) => {
      const n = savedNumber(calls, k, f);
      if (f.crowd === undefined || n === null) return [];
      const put = f.crowd.at === null ? "leave `data labels` out, or label one series" : `\`at ${f.crowd.at}\` on its line gives them room`;
      return [`${f.sheet} chart ${n}${f.title === null ? "" : ` "${f.title}"`}: its value labels print over each other, at 8 points too, in ${f.at ?? "its cells"}: ${put}`];
    }),
  );
}

/** The fewest points past a series' last value that leave its chart mostly empty. */
const TRAILING = 6;

/** A range that runs on past the last value in it by more points than it has values, cut to where they end; null for others. */
function endsEarly(book: WorkbookModel, ref: string): { readonly last: string; readonly cut: string } | null {
  const p = parseA1(ref);
  const sheet = p.ok ? book.sheets.find((s) => s.name === p.sheet) : undefined;
  if (!p.ok || sheet?.used == null || p.range.left !== p.range.right) return null;
  const { top, bottom, left } = p.range;
  let row = Math.min(bottom, sheet.used.bottom);
  const holds = (r: number): boolean => {
    const c = sheet.cells.get(r, left);
    return c !== undefined && (valueOf(c) !== null || c.input.kind === "formula");
  };
  while (row >= top && !holds(row)) row--;
  const drawn = row - top + 1;
  if (drawn < 1 || bottom - row < TRAILING || bottom - row <= drawn) return null;
  return { last: `row ${row}`, cut: formatA1({ ...p.range, bottom: row }, null) };
}

/** The receipt's line for each chart the save drew over a range that is mostly empty at its end. */
export function chartsPastValues(sent: Sent, after: WorkbookModel): string[] {
  const calls = sent.applied.map((a) => a.result.charts);
  return calls.flatMap((facts, k) =>
    facts.flatMap((f) => {
      const n = savedNumber(calls, k, f);
      const past = n === null ? [] : f.series.map((s) => endsEarly(after, s.values ?? "")).filter((x) => x !== null);
      const [one] = past;
      if (one === undefined || past.length < f.series.length) return [];
      return [
        `${f.sheet} chart ${n}${f.title === null ? "" : ` "${f.title}"`} is empty past ${one.last}, where its values end, so most of its width shows nothing: \`series ${one.cut}\` and categories to the same row on its line draw what there is`,
      ];
    }),
  );
}
