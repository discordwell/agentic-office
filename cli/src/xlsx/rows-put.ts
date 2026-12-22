// Lines of a sheet's file typed without the row their cells are in, put in the folder's file itself as the rows they
// say: the sheet row before each row line that lacks it, where the row is plain (row-numbers.ts), and cells typed side by
// side on one cell's line (side-by-side.ts). Every step of the save, and the folder where the line is not written, then
// read one text.
import { parseSheet, withCells, withRows } from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { putText } from "../laid.ts";
import type { WorkbookLayout } from "./layout.ts";

/** Puts the rows in the changed files, in `seen` too, the texts the save read; what the receipt says of them. */
export function rowsPut(p: Paths, now: WorkbookLayout, seen: Map<string, string | null>): string[] {
  return [...seen].flatMap(([path, text]) => {
    const name = /^sheets\/([^/]+)\.md$/u.exec(path)?.[1];
    if (text === null || name === undefined) return [];
    const base = now.sheets.get(path);
    const rows = withRows(path, text, parseSheet(text), base);
    const cells = withCells(rows?.text ?? text, base, base?.name ?? name);
    const put = cells ?? rows;
    if (put === null) return [];
    putText(p.folder, path, put.text);
    seen.set(path, put.text);
    return [...(rows?.notes ?? []), ...(cells?.notes ?? [])];
  });
}
