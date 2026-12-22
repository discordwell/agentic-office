// A table's rows typed on a slide as Markdown types them, read as the rows the folder writes (typed-rows.ts), before
// anything else reads the slide's lines; its notes are words.
import { rowsSaid, rowsTyped, type Form } from "../typed-rows.ts";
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

export function barRows(base: DeckBase, files: ReadonlyMap<string, string>): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || text === base.files[file] || !text.includes("|")) continue;
    const lines = text.split("\n");
    const notes = lines.findIndex((l) => NOTES.test(l));
    const own = notes < 0 ? lines : lines.slice(0, notes);
    const read = rowsTyped(own, form(base.files[file] ?? ""));
    if (read.rows.length + read.dashes.length > 0) out.set(file, [...read.lines.map((l) => l ?? ""), ...lines.slice(own.length)].join("\n"));
    const line = read.rows[0] ?? read.dashes[0] ?? read.unsure[0] ?? 1;
    noted.push(...rowsSaid(read).map((note) => ({ at: { file, line }, note })));
  }
  return { files: out, noted };
}
