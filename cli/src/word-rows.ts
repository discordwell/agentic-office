// A table's rows typed into a Word file's text as Markdown types them, put in the folder's file as its rows
// (typed-rows.ts) before a save reads it.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { folderText } from "@agentic-office/host/page-marks";
import { writeAtomic, type Paths } from "@agentic-office/host/state";
import { isBody } from "./layout.ts";
import { rowsSaid, rowsTyped, type Form } from "@agentic-office/service/ao";

const form = (base: string): Form => {
  const laid = new Set(base.split("\n"));
  return {
    typed: (l) => l.trim() !== "" && !laid.has(l) && !/^\{[0-9a-z]{6}\}/u.test(l),
    row: /^\s*(?:\{[0-9a-z]{6}\} )?(?:\[[^\]]*\] )?\| /u,
    other: /^\s*(?:[-•*] |#{1,9} |\d+[.)] |↳|\{|\[|⟦)/u,
    head: /^(?:\[[^\]]*\] )?⟦table/u,
    keepsDashes: true,
  };
};

/** The files of the text with such rows as the folder reads them, and what a save says of them. */
export function wordRowsRead(p: Paths, base: ReadonlyMap<string, string>): string[] {
  return [...base].flatMap(([path, was]) => {
    const file = join(p.folder, path);
    if (!isBody(path) || !existsSync(file)) return [];
    const now = folderText(file);
    if (now === was || !now.includes("|")) return [];
    const read = rowsTyped(now.split("\n"), form(was));
    if (read.rows.length + read.dashes.length > 0) writeAtomic(file, read.lines.filter((l) => l !== null).join("\n"));
    return rowsSaid(read).map((said) => `${path}: ${said}.`);
  });
}
