// Lines of a sheet's file typed without the row their cells are in, put in the folder's file itself as the rows they
// say: the sheet row before each row line that lacks it, where the row is plain (row-numbers.ts), and cells typed side by
// side on one cell's line (side-by-side.ts), and a row put in or taken out by hand, the rows under it numbered anew
// (rows-renumbered.ts). Every step of the save, and the folder where the line is not written, then
// read one text.
import { parseSheet, withCells, withRows, withRowsPutIn } from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { putText } from "../laid.ts";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";

/** The lines typed outside `path` that may name a row of its sheet by its new number: looks, charts and other sheets' formulas. */
function typedElsewhere(path: string, now: WorkbookLayout, seen: ReadonlyMap<string, string | null>): string[] {
  return [...seen].flatMap(([other, text]) => {
    if (other === path || text === null) return [];
    const laid = new Set((now.files.get(other)?.text ?? "").split("\n"));
    return text.split("\n").filter((l) => !laid.has(l) && (!other.startsWith("sheets/") || l.includes("!")));
  });
}

/** Puts the rows in the changed files, in `seen` too, the texts the save read; what the receipt says of them. */
export function rowsPut(p: Paths, now: WorkbookLayout, seen: Map<string, string | null>): string[] {
  return [...seen].flatMap(([path, text]) => {
    const name = /^sheets\/([^/]+)\.md$/u.exec(path)?.[1];
    if (text === null || name === undefined) return [];
    const base = now.sheets.get(path);
    const by = withRowsPutIn(text, base, base?.name ?? name, typedElsewhere(path, now, seen));
    const held = by?.text ?? text;
    const rows = withRows(path, held, parseSheet(held), base);
    const cells = withCells(rows?.text ?? held, base, base?.name ?? name);
    const put = cells ?? rows ?? by;
    if (put === null) return [];
    putText(p.folder, path, put.text);
    seen.set(path, put.text);
    return [...(by?.notes ?? []), ...(rows?.notes ?? []), ...(cells?.notes ?? [])];
  });
}
