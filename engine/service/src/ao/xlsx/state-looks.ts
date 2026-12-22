// The look a cell of a sheet's block takes with its words, where the block's looks go with them (contracts/states): a
// cell whose state the save changes, and each cell of a row it adds, takes the fill and the font's colour, bold and
// italic that word has in the block as the folder laid it out; a new row's state no row has takes none. A block whose
// cells a colour rule fills has no fills of its own, so its cells are left to the rule. A look line of format.md over
// the cell names its look, and stands.
import { wordOf, type StateColumn } from "@agentic-office/contracts/states";
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { blockOf, type Block } from "./blocks.ts";
import type { From, SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { grown } from "./new-looks.ts";
import { cellKey, type SheetLayout } from "./sheet.ts";
import { placeSaid, statesOf, type States, type Typed, type Written } from "./state-columns.ts";
import { PLAIN, type Dress } from "./state-dress.ts";
import { columnLooks } from "./state-new-columns.ts";
import { statesGiven, type StateGiven } from "./state-stands.ts";
import { wordsOf } from "./typed-words.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;
type Insert = Extract<SheetEdit, { kind: "insert" }>;
type SetCell = Extract<SheetEdit, { kind: "set" }>;

/** A range a line of format.md dresses, and the parts of its look that line changes; null for a whole look, `like B5`. */
interface Named {
  readonly area: Area;
  readonly gives: Partial<Dress> | null;
  /** The fill the line shows, changed or not. */
  readonly fill: string | undefined;
}

/** A sheet's edits as its blocks ask for them, read once. */
interface Own {
  readonly edits: readonly SheetEdit[];
  readonly sets: readonly SetCell[];
  readonly inserts: readonly Insert[];
  /** The cells written on rows an insert adds, by the line it goes after and the row. */
  readonly under: ReadonlyMap<string, readonly SetCell[]>;
  /** The ranges a line of format.md gives a colour or a fill, by the sheet's file's own numbers. */
  readonly named: readonly Named[];
  /** The rows the save deletes. */
  readonly gone: ReadonlySet<number>;
}

const rowOf = (at: string): number => {
  const a = parseA1(at);
  return a.ok ? a.range.top : 0;
};

function ownOf(edits: readonly SheetEdit[]): Own {
  const sets = edits.filter((e): e is SetCell => e.kind === "set");
  const under = sets.filter((e) => e.under?.axis === "rows");
  return {
    edits,
    sets: sets.filter((e) => e.under === undefined),
    inserts: edits.filter((e): e is Insert => e.kind === "insert" && e.axis === "rows"),
    under: Map.groupBy(under, (e) => `${e.under?.after ?? 0}:${rowOf(e.at)}`),
    named: edits.flatMap((e) => {
      if (e.kind !== "look" || e.from.file !== "format.md" || e.from.after === "") return [];
      const { fill, color, bold, italic, like, style } = e.target;
      const as = like === undefined ? null : parseA1(like);
      // A look like a range of cells is refused, and names none.
      const whole = as?.ok === true && (as.range.top !== as.range.bottom || as.range.left !== as.range.right);
      const inks = !whole && [fill, color, like, style].some((x) => x !== undefined);
      const a = inks ? parseA1(e.target.range) : null;
      const parts = Object.entries({ fill, color, bold, italic }).filter(([, v]) => v !== undefined);
      const gives: Partial<Dress> | null = style === undefined && (like === undefined || whole) ? Object.fromEntries(parts) : null;
      return a?.ok === true ? [{ area: a.range, gives, fill: /\bfill ([\dA-F]{6})\b/iu.exec(e.from.after)?.[1]?.toUpperCase() }] : [];
    }),
    gone: new Set(
      edits.flatMap((e) =>
        e.kind === "delete" && e.axis === "rows"
          ? Array.from({ length: e.last - e.first + 1 }, (_, k) => e.first + k)
          : [],
      ),
    ),
  };
}

/** The rows an insert adds, with what its own values and the lines under it type. */
function insertedRows(e: Insert, own: Own, left: number): Written[] {
  return Array.from({ length: e.count }, (_, n): Written => {
    const row = e.after + n + 1;
    const words = new Map<number, string | null>();
    for (const [letters, v] of Object.entries(e.values?.[n] ?? {})) {
      const a = parseA1(`${letters}1`);
      if (a.ok) words.set(a.range.left - left, wordsOf(v));
    }
    let from: From = { ...e.from, lines: e.from.lines.length === e.count ? e.from.lines.slice(n, n + 1) : e.from.lines };
    for (const s of own.under.get(`${e.after}:${row}`) ?? []) {
      const a = parseA1(s.at);
      if (a.ok) words.set(a.range.left - left, wordsOf(s.value));
      from = s.from;
    }
    return { row, copies: e.after, inserted: true, words, sheet: e.sheet, from };
  });
}

/** The rows of the block, and those written right under it as rows of it (row-below.ts), the save types a cell in. */
function typedRows(own: Own, b: Block): Written[] {
  const under = new Set(
    own.edits.flatMap((e) => {
      const like = e.kind === "look" && e.from.file !== "format.md" ? parseA1(e.target.like ?? "") : null;
      const at = e.kind === "look" ? parseA1(e.target.range) : null;
      return like?.ok === true && at?.ok === true && like.range.top === b.bottom ? [at.range.top] : [];
    }),
  );
  const out = new Map<number, Written>();
  for (const e of own.sets) {
    const a = parseA1(e.at);
    const row = a.ok ? a.range.top : 0;
    if (!a.ok || !((row >= b.data.first && row <= b.data.last) || under.has(row))) continue;
    const mine = out.get(row) ?? { row, copies: Math.min(row, b.bottom), inserted: false, words: new Map(), sheet: e.sheet, from: e.from };
    mine.words.set(a.range.left - b.left, wordsOf(e.value));
    out.set(row, mine);
  }
  return [...out.values()];
}

/** The look of the row's cell in the block's column `k`, and the words of the row it is from; null to leave it. */
function dressed(s: States, w: Written, k: number): { readonly dress: Dress; readonly said: string } | null {
  const col = s.columns[k];
  if (col == null) return null;
  const isNew = w.copies !== w.row;
  const typed = w.words.get(col.by) ?? (isNew && !w.words.has(col.by) ? "" : null);
  if (typed === null) return null;
  const still = s.still(wordOf(typed), col.by);
  const n = still ?? col.rows.get(wordOf(typed));
  if (n !== undefined) {
    const has = still !== null || n > s.block.data.last - s.block.data.first;
    return { dress: s.dress(n, k), said: `as "${typed.trim()}" ${has ? "has" : "had"} in ${placeSaid(s.place(n, k))}` };
  }
  if (!isNew || !col.sure) return null;
  return {
    dress: PLAIN,
    said:
      typed.trim() === ""
        ? "as its state is empty"
        : `as no other row says "${typed.trim()}": \`${cellKey(w.row, s.block.left + k)}: ${col.fill ? "fill" : "color"} RRGGBB\` in format.md gives it one`,
  };
}

const wordsSaid = (d: Partial<Dress>): string => {
  const words = [
    ...(d.bold === true ? ["bold"] : []),
    ...(d.italic === true ? ["italic"] : []),
    ...(d.color == null ? [] : [`color ${d.color}`]),
    ...(d.fill === undefined ? [] : [d.fill === null ? "no fill" : `fill ${d.fill}`]),
  ];
  if (words.length > 0) return words.join(" · ");
  return d.fill === undefined ? "a plain font" : "a plain look";
};

const covers = (a: Area, row: number, col: number): boolean =>
  row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;

/** The look the row's cell has before state `by` gives it one; null where the save changes that of the row it copies. */
function lookBefore(s: States, w: Written, k: number, by: number, typed: Typed): Dress | null {
  const { first, last } = s.block.data;
  const held = w.copies >= first && w.copies <= last && (w.copies === w.row || typed(w.copies, by) === undefined);
  return held ? s.dress(w.copies - first, k) : null;
}

/**
 * What a cell takes of its state's look `target` beside what the lines `over` it give: all they leave, where they give
 * it no other fill than its state's; null where they do, or give it a whole look.
 */
function besideNamed(target: Partial<Dress>, over: readonly Named[]): Partial<Dress> | null {
  const given = new Map<string, unknown>();
  for (const { gives, fill } of over) {
    const shown = gives?.fill ?? fill;
    if (gives === null || (shown !== undefined && shown !== target.fill)) return null;
    for (const [part, v] of Object.entries(gives)) given.set(part, v);
  }
  return Object.fromEntries(Object.entries(target).filter(([part]) => !given.has(part)));
}

/** The looks row `w`'s cells take with its states. */
function looksOf(s: States, w: Written, own: Own, typed: Typed): Look[] {
  const { left } = s.block;
  return s.columns.flatMap((col, k): Look[] => {
    const at = dressed(s, w, k);
    if (col === null || at === null) return [];
    const { fill, ...words } = at.dress;
    const over = own.named.filter((n) => covers(n.area, w.row, left + k));
    const target = besideNamed({ ...(col.fill ? { fill } : {}), ...(col.words ? words : {}) }, over);
    if (target === null || Object.keys(target).length === 0) return [];
    const has = lookBefore(s, w, k, col.by, typed);
    if (has !== null && Object.entries(target).every(([key, v]) => has[key as keyof Dress] === v)) return [];
    const cell: Area = { top: w.row, bottom: w.row, left: left + k, right: left + k };
    const now = w.inserted ? grown(cell, linesMoved(own.edits, w.sheet), { rows: "new", cols: "laid" }) : cell;
    if (now === null) return [];
    return [
      {
        kind: "look",
        sheet: w.sheet,
        target: { range: formatA1(now, null), ...target },
        from: { ...w.from, before: "", after: `${cellKey(w.row, left + k)} takes ${wordsSaid(target)}, ${at.said}` },
        ...(w.inserted ? { late: true as const, named: cellKey(w.row, left + k) } : {}),
      },
    ];
  });
}

/** The looks the save's cells take with their states, over each sheet's own edits, and the states it gives. */
export function stateLooks(
  model: WorkbookModel,
  layouts: Iterable<SheetLayout>,
  edits: readonly SheetEdit[],
): { readonly looks: readonly Look[]; readonly given: readonly StateGiven[] } {
  const [looks, given]: [Look[], StateGiven[]] = [[], []];
  const sheets = [...layouts];
  const bySheet = Map.groupBy(edits.filter((e) => e.kind !== "tab"), (e) => e.sheet);
  for (const base of sheets) {
    const sheet = model.sheets.find((x) => x.name === base.name);
    const own = ownOf(bySheet.get(base.name) ?? []);
    const wider = own.edits.some((e) => e.kind === "insert" && e.axis === "cols");
    if (sheet === undefined || (own.sets.length + own.inserts.length === 0 && !wider)) continue;
    for (const block of base.blocks) {
      const written = typedRows(own, block);
      const added = own.inserts
        .filter((e) => blockOf([block], e.after) !== undefined)
        .flatMap((e) => insertedRows(e, own, block.left));
      const rows = [...written, ...added];
      const words = new Map(written.map((w) => [w.row, w.words] as const));
      const typed: Typed = (row, k) => {
        const text = own.gone.has(row) ? null : words.get(row)?.get(k);
        return typeof text === "string" ? wordOf(text) : text;
      };
      const states = rows.length === 0 && !wider ? null : statesOf(model, sheet, sheets, base, block, typed);
      if (states === null) continue;
      looks.push(...columnLooks(states, own.edits));
      for (const w of rows) {
        looks.push(...looksOf(states, w, own, typed));
        given.push(...statesGiven(states, w, sheet, own.edits));
      }
    }
  }
  return { looks, given };
}
