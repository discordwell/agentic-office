// A drop-down list's choices on its format.md line: `validation B2:B9: takes one of: Yes, No` holds the choices typed
// into the rule, and `takes one of: Base, Low (from $D$6:$E$6)` the cells it reads. A save writes new choices typed
// in, or a new range in `(from …)` or in the choices' place, as the list's formula1, as Excel writes it, and such a line on cells no rule has
// makes a new list; its receipt names each cell of the list that holds a value the list does not offer.
import { shownText, takes, validationAt, valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, parseA1, quoteSheet } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";

/** A list rule as the file holds it. */
export interface ListOf {
  /** Its formula1, with no "=". */
  readonly formula: string;
  readonly typed: boolean;
  /** The choices its line shows; null when the cells it reads do not read. */
  readonly choices: readonly string[] | null;
  /** The cells it reads when its formula1 is a defined name, as the name holds them. */
  readonly named?: string | undefined;
}

export type ListChange =
  | { readonly kind: "write"; readonly formula: string }
  | { readonly kind: "same" }
  | { readonly kind: "refused"; readonly why: string };

/** Excel's limit on a list typed into its rule (core/sheet-ops/rule-list.ts). */
const TYPED_MOST = 255;
/** Cells of a list named one by one in the receipt; past this many the rest are counted. */
const NAMED = 6;

const LINE = /^takes one of:(?: (.*?))??(?: \(from ([^()]+)\))?$/u;
const sameRef = (a: string, b: string): boolean =>
  a.replaceAll("$", "").toLowerCase() === b.replaceAll("$", "").toLowerCase();
const sameChoices = (a: readonly string[], b: readonly string[] | null): boolean =>
  b !== null && a.length === b.length && a.every((x, i) => x === b[i]?.trim());
const refused = (why: string): ListChange => ({ kind: "refused", why });

/**
 * The cells a list reads as Excel writes a range chosen for one, absolute: a relative range in formula1 moves with each
 * cell of the list, so the list's second cell would read the range one row down. A name stays as it is.
 */
function absolute(ref: string): string {
  const p = parseA1(ref);
  if (!p.ok) return ref;
  const r = p.range;
  const [c, z] = [`$${columnLetters(r.left)}`, `$${columnLetters(r.right)}`];
  const at =
    p.whole === "cols"
      ? `${c}:${z}`
      : p.whole === "rows"
        ? `$${r.top}:$${r.bottom}`
        : r.top === r.bottom && r.left === r.right
          ? `${c}$${r.top}`
          : `${c}$${r.top}:${z}$${r.bottom}`;
  return `${p.sheet === null ? "" : `${quoteSheet(p.sheet)}!`}${at}`;
}

const cellsOf = (ref: string): string => ref.slice(ref.lastIndexOf("!") + 1).toUpperCase();

/**
 * The cells typed in a changed list's `(from …)` as its formula1: with $, but as typed where some $ stands in them or
 * the list's own range moves with its cells, each reading its own row's or column's.
 */
function readBy(base: ListOf, from: string): string {
  const moves = cellsOf(absolute(base.formula)) !== cellsOf(base.formula);
  return moves || from.includes("$") ? from : absolute(from);
}

/**
 * The cells or the name typed where the choices go, as Excel's own box takes them: `=$D$2:$D$9`, `D2:D9`, `from D2:D9`
 * or `=Rates`. Null for a choice; one cell with no sign before it may be one.
 */
function sourceOf(text: string): string | null {
  const m = /^(from )?(=)? *(\S.*)$/iu.exec(text.trim());
  const ref = m?.[3] ?? "";
  if (m?.[2] !== undefined) return ref;
  const p = parseA1(ref);
  return p.ok && p.whole !== "rows" && (m?.[1] !== undefined || ref.includes(":")) ? ref : null;
}

/** The choices typed after `takes one of:` as the list's formula1. */
function typedList(base: ListOf, text: string): ListChange {
  if (/ and \d+ more$/u.test(text))
    return refused(
      "the line shows only part of the list's choices: write every choice, or keep `(from …)` with the cells it reads",
    );
  const choices = text.split(",").map((c) => c.trim());
  if (choices.some((c) => c === ""))
    return refused("a choice is empty: write the choices between commas, `takes one of: Yes, No`");
  if (base.typed && sameChoices(choices, base.choices)) return { kind: "same" };
  const source = sourceOf(text);
  if (source !== null) return { kind: "write", formula: base.formula === "" ? absolute(source) : readBy(base, source) };
  const formula = `"${choices.map((c) => c.replaceAll('"', '""')).join(",")}"`;
  return formula.length - 2 > TYPED_MOST
    ? refused(
        `a list typed into its rule holds at most ${TYPED_MOST} characters: put the choices in cells, one row or one column, and write that range as \`(from A1:A20)\``,
      )
    : { kind: "write", formula };
}

/**
 * A new list's formula1 from its line's words, `takes one of: Yes, No` typed, or `takes one of: (from D2:D9)` the cells
 * it reads, `list Yes, No` alike; null when the words are no list's. A choice typed holds no comma, which parts the
 * choices, and no quote.
 */
export function newListOf(words: string): ListChange | null {
  const m = /^(?:takes one of:|list:? )(.*)$/u.exec(words.trim());
  if (m === null) return null;
  const rest = (m[1] ?? "").trim();
  const from = /(?:^| )\(from ([^()]+)\)$/u.exec(rest)?.[1];
  if (from !== undefined) return { kind: "write", formula: absolute(from.trim().replace(/^=/u, "")) };
  if (rest.includes('"'))
    return refused(
      "a choice typed into a list holds no comma or quote mark, as commas part the choices: put the choices in cells, one row or one column, and write that range as `(from A1:A20)`",
    );
  return typedList({ formula: "", typed: false, choices: null }, rest);
}

/** What the line's words ask of the list; null when they are no list's words. */
export function listChange(base: ListOf, words: string): ListChange | null {
  const m = LINE.exec(words.trim());
  if (m === null) return null;
  const [text, from] = [m[1] ?? "", m[2]?.trim().replace(/^=/u, "")];
  if (from === undefined) return typedList(base, text);
  if (!sameRef(from, base.formula)) return { kind: "write", formula: readBy(base, from) };
  // The cells alone, with no choices before them, ask for what they hold.
  if (text === "") return { kind: "same" };
  const choices = text.split(",").map((c) => c.trim());
  if (sameChoices(choices, base.choices) || base.typed) return { kind: "same" };
  if (base.named !== undefined) return refused(namedList(from, base.named));
  return refused(
    `its choices are what the cells of ${from} hold: write a new choice in a cell next to them and widen the range in \`(from …)\` to take it, or drop \`(from …)\` to type the choices into the rule`,
  );
}

/**
 * A list that reads a defined name's cells takes a new choice in one of them; a save writes no name, so a choice past
 * them needs the cells, one more of them, named in `(from …)` in the name's place.
 */
function namedList(name: string, cells: string): string {
  const bang = cells.lastIndexOf("!");
  const p = parseA1(cells.slice(bang + 1));
  const area = p.ok ? p.range : null;
  const more =
    area === null
      ? null
      : area.left === area.right
        ? { ...area, bottom: area.bottom + 1 }
        : { ...area, right: area.right + 1 };
  const wider = more === null ? "" : `, \`(from ${cells.slice(0, bang + 1)}${formatA1(more, null)})\``;
  return `its choices are what the cells of the name ${name} hold, ${cells}, and a save changes no name: write a new choice in one of those cells, or name the cells in its place${wider}, to take one past them, or drop \`(from …)\` to type the choices into the rule`;
}

const sentOf = (c: CellModel) => {
  const v = valueOf(c);
  return v === null || v.kind === "error" || (v.kind === "text" && v.s === "") ? null : v;
};

/**
 * "the drop-down list of Inputs!C3 does not offer what C3 holds: C3 "Late"", for one list edit on the sheet the saved
 * book names `sheet`; null when all fit.
 */
function offList(
  after: WorkbookModel,
  e: Extract<SheetEdit, { kind: "rule" }>,
  sheetName: string,
): string | null {
  const sheet = after.sheets.find((s) => s.name === sheetName);
  const first = e.rule.to[0];
  const v =
    sheet === undefined || first === undefined ? null : validationAt(sheet, first.top, first.left);
  if (sheet === undefined || v === null || (v.type !== "list" && e.rule.takes === undefined)) return null;
  const off: string[] = [];
  for (const a of e.rule.to)
    for (let row = a.top; row <= Math.min(a.bottom, a.top + 5000); row++)
      for (let col = a.left; col <= a.right; col++) {
        const c = sheet.cells.get(row, col);
        const sent = c === undefined ? null : sentOf(c);
        if (c === undefined || sent === null || takes(after, sheet, v, sent, c.at) !== false) continue;
        const at = formatA1({ top: row, left: col, bottom: row, right: col }, null);
        off.push(`${at} "${shownText(c, after).shown}"`);
      }
  if (off.length === 0) return null;
  const at = e.rule.to.map((a) => formatA1(a, null)).join(" ");
  const more = off.length > NAMED ? ` and ${off.length - NAMED} more` : "";
  if (v.type !== "list") return `the rule of ${sheetName}!${at} does not take what ${off.length === 1 ? "this cell holds" : `${off.length} of its cells hold`}: ${off.slice(0, NAMED).join(", ")}${more}. They stay as they are, and Excel refuses such an entry from now on`;
  return `the drop-down list of ${sheetName}!${at} does not offer what ${off.length === 1 ? "this cell holds" : `${off.length} of its cells hold`}: ${off.slice(0, NAMED).join(", ")}${more}. Write one of its choices there, or give the list that choice`;
}

/**
 * Each list a save gave other choices, and each new limit, whose cells hold a value it does not take, as the saved workbook holds them;
 * `named` gives each sheet's name in it, which a rename of the same save changed.
 */
export const offListLines = (
  after: WorkbookModel,
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] =>
  written.flatMap((e) =>
    e.kind === "rule" && (e.rule.list !== undefined || e.rule.takes !== undefined) ? (offList(after, e, named(e.sheet)) ?? []) : [],
  );
