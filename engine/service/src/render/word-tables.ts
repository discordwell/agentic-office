// A Word draft's notes on its tables and its end: a table short enough for one page that breaks across two, a
// paragraph that sits right under a table with no space between, and a body that ends with an empty paragraph Word
// can set alone on a blank last page.
import type { LayoutNote } from "@agentic-office/contracts/render";
import { keptWhole } from "../core/ops/table-keep.ts";
import type { Margins } from "./place.ts";
import { length, quote, tableExtents, type NoteContext } from "./word-measure.ts";

/** Space before a paragraph under a table below this, in points, sits its text against the table. */
const TIGHT = 4;
/** A table this share of the text area tall or less is short: split, it reads as broken (a longer one may break). */
const FITS = 0.5;

/** A table's rows, by the rows its paragraphs are in. */
export const tableRows = (ctx: NoteContext, table: string): ReadonlySet<string> =>
  new Set(ctx.layout.blocks.flatMap((b) => (b.cell?.table === table ? [b.cell.row] : [])));

/**
 * Each short table that starts on one page and runs on to the next, though it would fit on one, where the save's rule
 * keeps such a table whole (keptWhole): a longer one may break, its last two rows together.
 */
export function tableSplits(ctx: NoteContext, m: Margins): LayoutNote[] {
  const out: LayoutNote[] = [];
  const extents = tableExtents(ctx);
  for (const t of ctx.layout.tables) {
    const own = extents.filter((e) => e.table === t.anchor).sort((a, b) => a.page - b.page);
    const first = own[0];
    const p = first === undefined ? undefined : ctx.pages[first.page - 1];
    const rows = tableRows(ctx, t.anchor);
    if (first === undefined || p === undefined || own.length < 2 || !keptWhole(rows.size)) continue;
    const tall = own.reduce((h, e) => h + (e.rect.bottom - e.rect.top), 0);
    if (tall > FITS * (p.h - m.top - m.bottom)) continue;
    const rowsOn = (page: number): number =>
      new Set(
        ctx.layout.blocks.flatMap((b) =>
          b.cell?.table === t.anchor && ctx.placed.located.get(b.anchor)?.page === page
            ? [b.cell.row]
            : [],
        ),
      ).size;
    const next = own[1]?.page ?? first.page + 1;
    out.push({
      kind: "table_split",
      page: first.page,
      text: `page ${first.page}: the table {${t.anchor}} breaks across pages ${first.page} and ${next}, ${rowsOn(first.page)} of its ${rows.size} rows on page ${first.page}, though it fits on one page`,
    });
  }
  return out;
}

/** Each paragraph that starts on the page a table ends on, right under it, with less than TIGHT points between. */
export function tightAfterTables(ctx: NoteContext): LayoutNote[] {
  const out: LayoutNote[] = [];
  const blocks = ctx.layout.blocks;
  blocks.forEach((b, i) => {
    const prev = blocks[i - 1];
    const table = prev?.cell?.table;
    // A line that holds a picture or another object sits apart by its own height: only text reads as pressed.
    const text = b.text !== "" && !b.text.includes("⟦");
    if (b.cell !== null || !text || table === undefined || prev === undefined) return;
    const at = ctx.placed.located.get(b.anchor);
    const lastRow = blocks.filter((x) => x.cell?.row === prev.cell?.row);
    // A cell's own space after stands inside its row, above the table's bottom edge: only this space parts them.
    const gap = b.before;
    const ended = lastRow.some((x) => ctx.placed.located.get(x.anchor)?.page === at?.page);
    if (at === undefined || !ended || gap >= TIGHT) return;
    out.push({
      kind: "tight_after_table",
      page: at.page,
      text: `page ${at.page}: ${quote(b.text)} {${b.anchor}} sits right under the table {${table}}, with ${gap === 0 ? "no space" : `only ${gap} pt`} between them`,
    });
  });
  return out;
}

/** A paragraph under a table this many lines long or shorter reads as the table's note. */
const SHORT_LINES = 3;

/**
 * Each short paragraph right under a table that starts a page after the one the table ends on, and so reads as cut
 * off from its table.
 */
export function cutFromTables(ctx: NoteContext): LayoutNote[] {
  const out: LayoutNote[] = [];
  const blocks = ctx.layout.blocks;
  blocks.forEach((b, i) => {
    const prev = blocks[i - 1];
    const table = prev?.cell?.table;
    const at = ctx.placed.located.get(b.anchor);
    if (
      b.cell !== null ||
      b.text === "" ||
      table === undefined ||
      prev === undefined ||
      at === undefined
    )
      return;
    const ends = Math.max(
      0,
      ...blocks.flatMap((x) => {
        const page =
          x.cell?.row === prev.cell?.row ? ctx.placed.located.get(x.anchor)?.page : undefined;
        return page === undefined ? [] : [page];
      }),
    );
    if (ends === 0 || at.page <= ends || ctx.placed.linesIn(at.from, at.to).length > SHORT_LINES)
      return;
    out.push({
      kind: "cut_from_table",
      page: at.page,
      text: `page ${at.page}: ${quote(b.text)} {${b.anchor}}, right under the table {${table}}, starts page ${at.page} while the table ends page ${ends}: keep the table's last row with the next paragraph, or put the text above the table`,
    });
  });
  return out;
}

/**
 * The body's last paragraph, when it is empty and either the last page holds nothing or the text before it ends less
 * than a line above the foot of its page: Word then sets it alone on a page, a blank last page. The body always ends
 * with a paragraph, so the save keeps it; a person in Word deletes it.
 */
export function emptyLast(ctx: NoteContext, m: Margins): LayoutNote[] {
  const last = ctx.layout.blocks.filter((b) => b.cell === null).at(-1);
  const page = ctx.pages.at(-1);
  if (last === undefined || page === undefined || last.kind !== "paragraph" || last.text !== "")
    return [];
  const lines = ctx.body[page.page - 1] ?? [];
  const foot = page.h - m.bottom;
  const lowest = lines.reduce<(typeof lines)[number] | null>(
    (a, l) => (a === null || l.rect.bottom > a.rect.bottom ? l : a),
    null,
  );
  const left = lowest === null ? null : foot - lowest.rect.bottom;
  if (left !== null && (lowest === null || left > lowest.size * 1.2)) return [];
  const where =
    left === null
      ? `page ${page.page}, the last, holds only the body's last paragraph {${last.anchor}}, which is empty`
      : `page ${page.page}: the body ends with an empty paragraph {${last.anchor}}, and the text before it ends ${length(Math.max(0, left))} above the foot of the text area`;
  return [
    {
      kind: "empty_last",
      page: page.page,
      text: `${where}: Word sets it alone on a blank last page; the body always ends with a paragraph, so it stays, and a person in Word deletes it from the end of the text before it`,
    },
  ];
}
