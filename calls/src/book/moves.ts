// Where a save's inserts and deletes leave the rows and columns of a sheet, and addresses in words carried through them.
import { mapped, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { shiftFormula, type LineChange, type SheetOrder } from "@agentic-office/service/core/formula";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, MAX_COLS, MAX_ROWS, parseA1, type Area } from "@agentic-office/types";
import type { BookMoved } from "./types.ts";

type Line = Extract<SheetEdit, { kind: "insert" | "delete" }>;

export interface Moves {
  readonly any: boolean;
  /** Where a row or column of the file given stands in the file given back; null where it is gone. */
  row(n: number): number | null;
  col(n: number): number | null;
  /** The row or column of the file given that this one was; null for a new one. */
  wasRow(n: number): number | null;
  wasCol(n: number): number | null;
  /** An area through them; null where none of it is left. */
  area(a: Area): Area | null;
  /** The changes a formula is shifted by, each at the lines of the file given: the last of the sheet first. */
  readonly changes: readonly LineChange[];
}

const SAME: Moves = { any: false, row: (n) => n, col: (n) => n, wasRow: (n) => n, wasCol: (n) => n, area: (a) => a, changes: [] };

export function movesOf(sheet: SheetModel, lines: readonly Line[]): Moves {
  if (lines.length === 0) return SAME;
  const [to, from] = [new Map<string, number | null>(), new Map<string, number>()];
  const at = (axis: "rows" | "cols", n: number): number | null => {
    const key = `${axis}${n}`;
    const known = to.get(key);
    if (known !== undefined) return known;
    const now = mapped(n, axis, lines);
    to.set(key, now);
    return now;
  };
  const used = sheet.used ?? { top: 1, left: 1, bottom: 1, right: 1 };
  const reach = lines.reduce((n, l) => Math.max(n, l.kind === "insert" ? l.after : l.last), 0) + 1;
  for (const [axis, last] of [["rows", Math.max(used.bottom, reach)], ["cols", Math.max(used.right, reach)]] as const)
    for (let n = 1; n <= last; n++) {
      const now = at(axis, n);
      if (now !== null) from.set(`${axis}${now}`, n);
    }
  const net = (axis: "rows" | "cols"): number =>
    lines.reduce((n, l) => (l.axis !== axis ? n : l.kind === "insert" ? n + l.count : n - (l.last - l.first + 1)), 0);
  const [rows, cols] = [net("rows"), net("cols")];
  const back = (axis: "rows" | "cols", n: number): number | null => {
    const was = from.get(`${axis}${n}`);
    if (was !== undefined) return was;
    const past = axis === "rows" ? [Math.max(used.bottom, reach), rows] as const : [Math.max(used.right, reach), cols] as const;
    return n > past[0] + past[1] ? n - past[1] : null;
  };
  /** The first line kept from `a` towards `z`. */
  const edge = (axis: "rows" | "cols", a: number, z: number): number | null => {
    for (let n = a; ; n += a <= z ? 1 : -1) {
      const now = at(axis, n);
      if (now !== null || n === z) return now;
    }
  };
  const changes = lines
    .map((l): LineChange => ({ sheet: sheet.key, axis: l.axis === "rows" ? "row" : "col", at: l.kind === "insert" ? l.after + 1 : l.first, delta: l.kind === "insert" ? l.count : l.first - l.last - 1 }))
    .toSorted((a, b) => b.at - a.at);
  return {
    any: true,
    row: (n) => at("rows", n),
    col: (n) => at("cols", n),
    wasRow: (n) => back("rows", n),
    wasCol: (n) => back("cols", n),
    area(a) {
      const [top, bottom] = [edge("rows", a.top, a.bottom), edge("rows", a.bottom, a.top)];
      const [left, right] = [edge("cols", a.left, a.right), edge("cols", a.right, a.left)];
      return top === null || bottom === null || left === null || right === null ? null : { top, bottom, left, right };
    },
    changes,
  };
}

/** A sheet's own line through its moves: the cells and rows its words name, and not its paper, A4. */
export const carriedSheet = (text: string, moves: Moves): string =>
  text
    .replace(/(?<=\bprints only )[A-Z0-9:$, ]+/gu, (cells) => carried(cells, moves))
    .replace(/(?<=\bprints (?:rows?|columns?) )(\w+)(?: to (\w+))?/gu, (all, a: string, z: string | undefined) => {
      const rows = /^\d+$/u.test(a);
      const at = (s: string): string => {
        const p = parseA1(`${s}:${s}`);
        const now = p.ok ? (rows ? moves.row(p.range.top) : moves.col(p.range.left)) : null;
        return now === null ? s : rows ? String(now) : columnLetters(now);
      };
      return z === undefined ? at(a) : `${at(a)} to ${at(z)}`;
    });

/** The runs of a sheet's rows and columns that stand elsewhere, or are gone: the last of them to the sheet's end. */
export function movedIn(sheet: SheetModel, moves: Moves): BookMoved[] {
  if (!moves.any) return [];
  const out: BookMoved[] = [];
  for (const [axis, of, end, to] of [["rows", "row", MAX_ROWS, moves.row], ["columns", "col", MAX_COLS, moves.col]] as const) {
    // Past the last line put in or taken out all lines move alike.
    const last = moves.changes.reduce((n, c) => (c.axis === of ? Math.max(n, c.at + Math.max(0, -c.delta)) : n), 0);
    let run: { from: number; count: number; to: number | null } | null = null;
    for (let n = 1; n <= last; n++) {
      const now = to(n);
      if (run !== null && (now === null ? run.to === null : run.to !== null && now - run.to === n - run.from)) run.count++;
      else {
        if (run !== null) out.push({ sheet: sheet.name, axis, ...run });
        run = now === n ? null : { from: n, count: 1, to: now };
      }
    }
    if (run !== null) out.push({ sheet: sheet.name, axis, ...run, count: run.to === null ? run.count : end - Math.max(run.from, run.to) + 1 });
  }
  return out;
}

/** A formula as the file stores it, through the moves of every sheet. */
export function shifted(stored: string, host: SheetModel, order: SheetOrder, changes: readonly LineChange[]): string {
  let text = stored;
  for (const change of changes) {
    const s = shiftFormula(text, { host: host.key, sheets: order }, change);
    if (s.ok) text = s.text;
  }
  return text;
}

const TOKEN = /(?<![\w.$!'])(?:\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$\d{1,7}:\$\d{1,7})(?![\w(!])/gu;

/** The words of a line with the addresses in them, which are of its own sheet, carried through its moves. */
export function carried(text: string, moves: Moves): string {
  if (!moves.any) return text;
  return text.replace(TOKEN, (ref) => {
    const p = parseA1(ref);
    const to = p.ok ? moves.area(p.range) : null;
    if (to === null) return ref;
    const plain = formatA1(to, null);
    if (!ref.includes("$")) return plain;
    // Each corner keeps the signs it had.
    const signs = ref.split(":").map((c) => [/^\$/u.test(c), /\$\d/u.test(c) && !/^\$\d/u.test(c)] as const);
    return [[to.left, to.top], [to.right, to.bottom]]
      .slice(0, signs.length)
      .map(([col = 1, row = 1], k) => `${signs[k]?.[0] === true ? "$" : ""}${columnLetters(col)}${signs[k]?.[1] === true ? "$" : ""}${row}`)
      .join(":");
  });
}
