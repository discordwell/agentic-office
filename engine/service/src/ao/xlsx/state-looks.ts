// The look a cell of a sheet's block takes with its words, where the block's looks go with them (contracts/states): a
// cell whose state the save changes, and each cell of a row it adds, takes the fill and the font's colour, bold and
// italic that word has in the block as the folder laid it out; a new row's state no row has takes none. A block whose
// cells a colour rule fills has no fills of its own, so its cells are left to the rule. A look line of format.md over
// the cell names its look, and stands.
import { stateColumns, wordOf, type StateCell, type StateColumn } from "@agentic-office/contracts/states";
import { formatA1, parseA1, type Area, type ValueInput } from "@agentic-office/types";
import { startXf } from "../../core/sheet-ops/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { blockOf, type Block } from "./blocks.ts";
import { rowCellText } from "./diff-ctx.ts";
import type { From, SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";
import { lookOf } from "./looks.ts";
import { grown } from "./new-looks.ts";
import { cellKey, type SheetLayout } from "./sheet.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;
type Insert = Extract<SheetEdit, { kind: "insert" }>;
type SetCell = Extract<SheetEdit, { kind: "set" }>;

/** The parts of a cell's look that go with a state, as a format target sets them. */
interface Dress {
  readonly fill: string | null;
  readonly color: string | null;
  readonly bold: boolean;
  readonly italic: boolean;
}

/** A block as the folder laid it out, and what each of its columns' looks go with. */
interface States {
  readonly block: Block;
  readonly columns: readonly (StateColumn | null)[];
  /** Data row `n`, from 0, its cell in the block's column `k`. */
  readonly dress: (n: number, k: number) => Dress;
}

/** A row the save writes in a block: the words it types by the block's columns. */
interface Written {
  /** Its number: the folder's, or, of an inserted row, the one the sheet's file writes it with. */
  readonly row: number;
  /** The row whose look it has before its states give it theirs: its own, or, of a new row, the one above. */
  readonly copies: number;
  /** An insert adds it, so its looks go once that is in. */
  readonly inserted: boolean;
  readonly words: Map<number, string | null>;
  readonly sheet: string;
  readonly from: From;
}

/** The words a typed value shows; null for a formula, whose words are not known until it is worked out. */
function wordsOf(v: ValueInput): string | null {
  if (typeof v === "string") return v.startsWith("=") ? null : v;
  if (v === null || typeof v !== "object") return v === null ? "" : String(v);
  return "text" in v ? v.text : "date" in v ? v.date : String(v.number);
}

function dressOf(model: WorkbookModel, sheet: SheetModel, row: number, col: number): Dress {
  const words = lookOf(model.styles, startXf(sheet, { sheet: sheet.key, row, col }))?.words ?? [];
  const hex = (kind: string): string | null =>
    words.find((w) => w.startsWith(`${kind} `))?.slice(kind.length + 1) ?? null;
  return { fill: hex("fill"), color: hex("color"), bold: words.includes("bold"), italic: words.includes("italic") };
}

function statesOf(model: WorkbookModel, sheet: SheetModel, base: SheetLayout, block: Block): States | null {
  const { first, last } = block.data;
  const dress = (n: number, k: number): Dress => dressOf(model, sheet, first + n, block.left + k);
  const cell = (n: number, k: number): StateCell => {
    const d = dress(n, k);
    const text = rowCellText(base, first + n, block.left + k) ?? "";
    return {
      word: wordOf(text.replace(/^→\s*/u, "")),
      fill: d.fill ?? "",
      ink: d.color ?? "",
      words: `${d.color ?? ""} ${d.bold} ${d.italic}`,
    };
  };
  const width = block.right - block.left + 1;
  const columns = stateColumns(
    Array.from({ length: last - first + 1 }, (_, n) => Array.from({ length: width }, (_x, k) => cell(n, k))),
  );
  return columns.some((c) => c !== null) ? { block, columns, dress } : null;
}

/** A sheet's edits as its blocks ask for them, read once. */
interface Own {
  readonly edits: readonly SheetEdit[];
  readonly sets: readonly SetCell[];
  readonly inserts: readonly Insert[];
  /** The cells written on rows an insert adds, by the line it goes after and the row. */
  readonly under: ReadonlyMap<string, readonly SetCell[]>;
  /** The ranges whose look a line of format.md names, by the sheet's file's own numbers. */
  readonly named: readonly Area[];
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
      const { fill, color, like, style } = e.target;
      const inks = [fill, color, like, style].some((x) => x !== undefined);
      const a = inks ? parseA1(e.target.range) : null;
      return a?.ok === true ? [a.range] : [];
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
  const n = col.rows.get(wordOf(typed));
  if (n !== undefined)
    return { dress: s.dress(n, k), said: `as "${typed.trim()}" has in ${cellKey(s.block.data.first + n, s.block.left + k)}` };
  if (!isNew || !col.sure) return null;
  return {
    dress: { fill: null, color: null, bold: false, italic: false },
    said:
      typed.trim() === ""
        ? "as its state is empty"
        : `as no other row says "${typed.trim()}": \`${cellKey(w.row, s.block.left + k)}: ${col.fill ? "fill" : "color"} RRGGBB\` in format.md gives it one`,
  };
}

const wordsSaid = (d: Dress, col: StateColumn): string => {
  const words = [
    ...(col.words && d.bold ? ["bold"] : []),
    ...(col.words && d.italic ? ["italic"] : []),
    ...(col.words && d.color !== null ? [`color ${d.color}`] : []),
    ...(!col.fill ? [] : [d.fill === null ? "no fill" : `fill ${d.fill}`]),
  ];
  return words.length === 0 ? "a plain look" : words.join(" · ");
};

const covers = (a: Area, row: number, col: number): boolean =>
  row >= a.top && row <= a.bottom && col >= a.left && col <= a.right;

/** The look the row's cell has before its state gives it one; null where the save changes the row it copies. */
function lookBefore(s: States, w: Written, k: number, moved: ReadonlySet<number>): Dress | null {
  const { first, last } = s.block.data;
  const held = w.copies >= first && w.copies <= last && (w.copies === w.row || !moved.has(w.copies));
  return held ? s.dress(w.copies - first, k) : null;
}

/** The looks row `w`'s cells take with its states; `moved`: the rows the save deletes or gives another state. */
function looksOf(s: States, w: Written, own: Own, moved: ReadonlySet<number>): Look[] {
  const { left } = s.block;
  return s.columns.flatMap((col, k): Look[] => {
    const at = dressed(s, w, k);
    if (col === null || at === null || own.named.some((a) => covers(a, w.row, left + k))) return [];
    const { fill, ...words } = at.dress;
    const target = { ...(col.fill ? { fill } : {}), ...(col.words ? words : {}) };
    const has = lookBefore(s, w, k, moved);
    if (has !== null && Object.entries(target).every(([key, v]) => has[key as keyof Dress] === v)) return [];
    const cell: Area = { top: w.row, bottom: w.row, left: left + k, right: left + k };
    const now = w.inserted ? grown(cell, linesMoved(own.edits, w.sheet), { rows: "new", cols: "laid" }) : cell;
    if (now === null) return [];
    return [
      {
        kind: "look",
        sheet: w.sheet,
        target: { range: formatA1(now, null), ...target },
        from: { ...w.from, before: "", after: `${cellKey(w.row, left + k)} takes ${wordsSaid(at.dress, col)}, ${at.said}` },
        ...(w.inserted ? { late: true as const, named: cellKey(w.row, left + k) } : {}),
      },
    ];
  });
}

/** The looks the save's cells take with their states, over each sheet's own edits. */
export function stateLooks(
  model: WorkbookModel,
  layouts: Iterable<SheetLayout>,
  edits: readonly SheetEdit[],
): Look[] {
  const out: Look[] = [];
  const bySheet = Map.groupBy(edits.filter((e) => e.kind !== "tab"), (e) => e.sheet);
  for (const base of layouts) {
    const sheet = model.sheets.find((x) => x.name === base.name);
    const own = ownOf(bySheet.get(base.name) ?? []);
    if (sheet === undefined || own.sets.length + own.inserts.length === 0) continue;
    for (const block of base.blocks) {
      const typed = typedRows(own, block);
      const added = own.inserts
        .filter((e) => blockOf([block], e.after) !== undefined)
        .flatMap((e) => insertedRows(e, own, block.left));
      const rows = [...typed, ...added];
      const states = rows.length === 0 ? null : statesOf(model, sheet, base, block);
      const moved = new Set([...own.gone, ...typed.map((w) => w.row)]);
      if (states !== null) for (const w of rows) out.push(...looksOf(states, w, own, moved));
    }
  }
  return out;
}
