// The look lines a save wrote read back from the saved file: each cell that holds something and not the look its line
// gave it is named with its line, so the receipt never says a look was written that the file does not show. Of two
// lines on one cell the later one's word stands, as a format call lays them.
import type { FormatTargetInput } from "@agentic-office/contracts";
import { formatA1, type Area } from "@agentic-office/types";
import { isFilled } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetEdit } from "./edits.ts";
import { lookOf } from "./looks.ts";
import { areaNow, givesLook } from "./new-looks.ts";

type Look = Extract<SheetEdit, { kind: "look" }>;

/** Rows read back at either end of a look's cells; those between are written as they are. */
const READ = 200;
/** Cells named for a line; past this many the rest are counted. */
const NAMED = 4;

/** What a line asks of each kind of word it names, by the word's first part: the word the folder shows, "" for none. */
function asked(t: FormatTargetInput): Map<string, string> {
  const out = new Map<string, string>();
  const flag = (kind: "bold" | "italic" | "wrap"): void => {
    if (t[kind] !== undefined) out.set(kind, t[kind] ? kind : "");
  };
  if (t.numberFormat !== undefined)
    out.set("number", t.numberFormat === "General" ? "" : `number ${t.numberFormat}`);
  for (const kind of ["bold", "italic", "wrap"] as const) flag(kind);
  for (const kind of ["color", "fill"] as const) {
    const v = t[kind];
    if (v !== undefined)
      out.set(kind, v === null || (kind === "color" && v === "000000") ? "" : `${kind} ${v.toUpperCase()}`);
  }
  if (t.align !== undefined) out.set("align", `align ${t.align}`);
  if (t.underline !== undefined) out.set("underlined", t.underline ? "underlined" : "");
  if (t.strike !== undefined) out.set("struck", t.strike ? "struck through" : "");
  if (t.vertical !== undefined) out.set("vertical", t.vertical === "bottom" ? "" : `vertical ${t.vertical}`);
  if (t.rotate !== undefined) out.set("rotate", t.rotate === 0 ? "" : `rotate ${t.rotate}`);
  return out;
}

/** The rows of `a` read back, among those the sheet uses. */
function rowsRead(s: SheetModel, a: Area): number[] {
  const bottom = Math.min(a.bottom, s.used?.bottom ?? 0);
  const rows = Array.from({ length: Math.max(0, bottom - a.top + 1) }, (_, k) => a.top + k);
  return rows.length <= 2 * READ ? rows : [...rows.slice(0, READ), ...rows.slice(-READ)];
}

/** The word each look line of a sheet leaves on each cell read back, by the cell, then the word's kind. */
function expected(s: SheetModel, looks: readonly Look[], written: readonly SheetEdit[]): Map<string, Map<string, [Look, string]>> {
  const out = new Map<string, Map<string, [Look, string]>>();
  for (const e of looks) {
    const a = areaNow(e, written);
    const words = asked(e.target);
    const whole = e.target.like !== undefined || e.target.style !== undefined || !givesLook(e);
    for (const row of a === null ? [] : rowsRead(s, a))
      for (const c of s.cells.row(row)) {
        if (a === null || c.at.col < a.left || c.at.col > a.right || !isFilled(c)) continue;
        const key = `${row}:${c.at.col}`;
        const on = whole ? new Map<string, [Look, string]>() : (out.get(key) ?? new Map<string, [Look, string]>());
        for (const [kind, word] of words) on.set(kind, [e, word]);
        out.set(key, on);
      }
  }
  return out;
}

/** Each look line of format.md the save wrote whose cells do not hold its look in the saved book, a line each. */
export function looksNotHeld(
  after: WorkbookModel,
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] {
  const off = new Map<Look, string[]>();
  for (const s of after.sheets) {
    const mine = written.filter(
      (e): e is Look => e.kind === "look" && named(e.sheet) === s.name && e.target.width === undefined,
    );
    // As they are sent: the looks taken off first, then a new row's from the row above, the lines', the late ones.
    const rank = (e: Look): number =>
      e.from.after === "" ? 0 : e.from.file !== "format.md" ? 1 : e.late === true ? 3 : 2;
    const line = (e: Look): number => e.from.lines[0] ?? 0;
    const looks = mine.toSorted((a, b) => rank(a) - rank(b) || line(a) - line(b));
    for (const [key, words] of expected(s, looks, written)) {
      const [row = 0, col = 0] = key.split(":").map(Number);
      const c = s.cells.get(row, col);
      const held = c === undefined ? [] : (lookOf(after.styles, c.xf)?.words ?? []);
      for (const [kind, [e, word]] of words) {
        const has = held.find((w) => w.split(" ")[0] === kind) ?? "";
        if (e.from.file !== "format.md" || has.toUpperCase() === word.toUpperCase()) continue;
        const at = formatA1({ top: row, left: col, bottom: row, right: col }, null);
        off.set(e, [...(off.get(e) ?? []), at]);
      }
    }
  }
  return [...off].map(([e, all]) => {
    const ats = [...new Set(all)];
    const more = ats.length > NAMED ? ` and ${ats.length - NAMED} more cells` : "";
    return `${e.from.file} line ${e.from.lines[0] ?? 0}, ${e.target.range}: ${e.from.after}: not the look of ${ats.slice(0, NAMED).join(", ")}${more} in the saved file: write the line again and save`;
  });
}
