// A workbook's cells for ao's tests as they are held and as they are shown, with what of each sheet a reader sees
// first: its merged cells and the rows that stay as it scrolls.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core/opc";
import { shownText } from "@agentic-office/service/core/regions";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";

export interface ShownSheet {
  readonly name: string;
  /** Each row's cells as shown, "" for an empty one, as wide as the sheet's widest row. */
  readonly rows: string[][];
  /** What each cell holds, by address: a number or a text. */
  readonly held: ReadonlyMap<string, number | string>;
  /** How each cell with a side of its own stands, by address: "right", "left 1" with its indent; "bold" added to a bold one. */
  readonly stands: ReadonlyMap<string, string>;
  readonly merged: string[];
  readonly frozenRows: number;
}

const at = (row: number, col: number): string => `${columnLetters(col)}${row}`;

/** A workbook file's sheets, in their order. */
export function sheetsShown(file: string): ShownSheet[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (read?.ok !== true) throw new Error(`${file} does not open`);
  const { model } = read;
  return model.sheets.map((s) => {
    const cells = s.cells.rowNumbers().flatMap((r) => s.cells.row(r));
    const wide = Math.max(0, ...cells.map((c) => c.at.col));
    const rows = Array.from({ length: Math.max(0, ...cells.map((c) => c.at.row)) }, () => Array.from({ length: wide }, () => ""));
    const held = new Map<string, number | string>();
    const stands = new Map<string, string>();
    for (const c of cells) {
      const row = rows[c.at.row - 1];
      if (row !== undefined) row[c.at.col - 1] = shownText(c, model).shown;
      const look = model.styles.classOf(c.xf);
      const indent = look?.align.indent ?? 0;
      stands.set(at(c.at.row, c.at.col), [look?.align.horizontal ?? "", indent > 0 ? String(indent) : "", look?.font.bold === true ? "bold" : ""].filter((x) => x !== "").join(" "));
      const v = c.cached;
      if (v?.kind === "number") held.set(at(c.at.row, c.at.col), v.n);
      else if (v?.kind === "text") held.set(at(c.at.row, c.at.col), v.s);
    }
    return { name: s.name, rows, held, stands, merged: s.merges.map((m) => `${at(m.top, m.left)}:${at(m.bottom, m.right)}`), frozenRows: s.frozen?.rows ?? 0 };
  });
}
