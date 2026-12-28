// A table's rows typed on a slide as Markdown types them, read as the rows the folder writes (typed-rows.ts), before
// anything else reads the slide's lines; its notes are words.
import { headRule } from "@agentic-office/contracts/marks";
import { rowsSaid, rowsTyped, type Form } from "@agentic-office/service/ao";
import type { Noted } from "./change.ts";
import type { DeckBase } from "./folder.ts";

const NOTES = /^notes(?: \{[a-z0-9]+\})?:/u;

const form = (base: string): Form => {
  const laid = new Set(base.split("\n"));
  return {
    typed: (l) => l.trim() !== "" && !laid.has(l),
    row: /^\s*\|/u,
    other: /^\s*(?:[-•*] |#|\d+[.)] |\{|\[|[\w ]{1,24}(?: · [^:|]*)?:(?: |$))/u,
    head: /^\s*(?:[A-Za-z][\w ]*(?: · [^:]*)?: ?)?table\b[^|]*$|^\{[a-z0-9]+\} (?:[^:|]* · )?table \d+ × \d+\b[^|]*$/u,
  };
};

const ROW = /^\|.*\|\s*$/u;
const isRule = (l: string): boolean => ROW.test(l) && headRule(l.trim().slice(1, -1).split("|").map((c) => c.trim())) !== null;
/**
 * The lines, a table typed as Markdown at the left edge under no line it belongs to given a `table` line, in the dashes'
 * place; and the lines of those dashes, from 1.
 */
function tabled(lines: readonly string[]): { readonly lines: readonly string[]; readonly dashes: readonly number[] } {
  const out = [...lines];
  const dashes: number[] = [];
  lines.forEach((l, k) => {
    if (!ROW.test(l) || !isRule(lines[k + 1] ?? "")) return;
    const above = lines.slice(0, k).findLast((x) => x.trim() !== "") ?? "";
    // Under a place's own line, `content:`, it is that place's table.
    if (/^\s*\|/u.test(above) || (/:\s*$/u.test(above) && !NOTES.test(above)) || /\btable\b/u.test(above.split(":")[0] ?? "")) return;
    [out[k], out[k + 1]] = ["table", l];
    dashes.push(k + 2);
  });
  return { lines: out, dashes };
}

export function barRows(base: DeckBase, files: ReadonlyMap<string, string>): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || text === base.files[file] || !text.includes("|")) continue;
    const typed = text.split("\n");
    const { lines, dashes } = tabled(typed);
    const notes = lines.findIndex((l) => NOTES.test(l));
    const own = notes < 0 ? lines : lines.slice(0, notes);
    const read = rowsTyped(own, form(base.files[file] ?? ""));
    const parted = read.rows.length + read.dashes.length > 0;
    if (parted || lines.some((l, k) => l !== typed[k]))
      out.set(file, [...(parted ? read.lines.map((l) => l ?? "") : own), ...lines.slice(own.length)].join("\n"));
    const line = read.rows[0] ?? read.dashes[0] ?? read.unsure[0] ?? dashes[0] ?? 1;
    noted.push(...rowsSaid({ ...read, dashes: [...read.dashes, ...dashes] }).map((note) => ({ at: { file, line }, note })));
  }
  return { files: out, noted };
}
