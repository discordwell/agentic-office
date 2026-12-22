// What a Word file's open prints after its guide: body.md with its line numbers, or where the folder splits the body
// (SWITCHES.fileChars) the files of body/ in order, whole while they fit. The guide lists them all with their headings.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { textsNow } from "./layout.ts";
import { wordSums } from "./left-untrue.ts";
import { numbered, openedSaid, readOn, size, within, type Shown } from "./open-print.ts";
import { marksSaid } from "./page-marks.ts";
import type { Said } from "./verbs.ts";
import { workingLine } from "./working.ts";

function shownIn(p: Paths, room: number): Shown {
  const paths = filesUnder(p.folder)
    .filter((path) => path === "body.md" || path.startsWith("body/"))
    .sort();
  const parts = paths.map((path, k) => [
    ...(k === 0 ? marksSaid(p) : []),
    `${path}:`,
    ...numbered(readFileSync(join(p.folder, path), "utf8")),
  ]);
  const whole = (n: number): string[] => parts.slice(0, n).flatMap((l, k) => (k === 0 ? l : ["", ...l]));
  let n = 0;
  while (n < parts.length && size(whole(n + 1)) <= room) n++;
  const [first = "body.md"] = paths;
  const next = paths[n];
  if (n === 0) return { then: ` and the start of ${first}`, lines: within(parts[0] ?? [], room, p.folder, paths) };
  const all = next === undefined;
  return {
    then: `, then ${n === 1 ? first : all ? "every file of body/" : `the first ${n} files of body/`}`,
    lines: [...whole(n), ...(all ? [] : ["", readOn(p.folder, next)])],
  };
}

/** `first`: what became of the file and its folder. */
export const wordOpened = (p: Paths, ...first: readonly string[]): Said =>
  openedSaid({
    kind: "docx",
    name: p.name,
    folder: p.folder,
    first,
    holds: `${p.folder}/ holds the document as text, beside the file until ao close removes it, for a file opened only to read too.`,
    working: workingLine(p),
    guide: readFileSync(join(p.folder, "README.md"), "utf8").trimEnd(),
    text: (room) => shownIn(p, room),
    last: wordSums(textsNow(p)),
  });
