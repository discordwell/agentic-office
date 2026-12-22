// The sheet row put before each row line the agent typed without it, where the row is plain (row-numbers.ts), in the
// folder's file itself: every step of the save, and the folder where the line is not written, then read one text.
import { parseSheet, withRows } from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { putText } from "../laid.ts";
import type { WorkbookLayout } from "./layout.ts";

/** Puts the rows in the changed files, in `seen` too, the texts the save read; what the receipt says of them. */
export function rowsPut(p: Paths, now: WorkbookLayout, seen: Map<string, string | null>): string[] {
  return [...seen].flatMap(([path, text]) => {
    if (text === null || !/^sheets\/[^/]+\.md$/u.test(path)) return [];
    const put = withRows(path, text, parseSheet(text), now.sheets.get(path));
    if (put === null) return [];
    putText(p.folder, path, put.text);
    seen.set(path, put.text);
    return put.notes;
  });
}
