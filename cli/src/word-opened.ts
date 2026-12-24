// What a Word file's open prints after its guide: header-footer.md where it is a few lines, whose words a change of the
// body may have to go with, then body.md with its line numbers, or where the folder splits the body (SWITCHES.fileChars)
// the files of body/ in order, whole while they fit. The guide lists them all with their headings.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import type { Paths } from "@agentic-office/host/state";
import { bodyUnder } from "@agentic-office/host/store";
import { textsNow } from "./layout.ts";
import { wordSums } from "./left-untrue.ts";
import { numbered, openedSaid, readOn, size, within, type Shown } from "./open-print.ts";
import { marksSaid } from "./page-marks.ts";
import type { Said } from "./verbs.ts";
import { workingLine } from "./working.ts";

const HEADERS = "header-footer.md";
/** The most lines, and characters by `size`, of header-footer.md an open prints. */
const FEW = { lines: 6, size: 900 };

/** A line of a header or footer that has no words. */
const BLANK = /^(?:\{[0-9a-z]{6}\}\+? ?)?(?:\[[^\]]*\] ?)?$/u;

/** A header or footer with words of its own, no page number alone, which a reader of plain text may take for a line of the text. */
const SHOWN = "The pages show these lines already: do not write them into the text as well, here or in a file made from this one.";
const says = (line: string): boolean => /\p{L}/u.test(line.replace(/\{[^}]*\}|\[[^\]]*\]|⟦[^⟧]*⟧/gu, ""));

/** header-footer.md's lines as an open prints them; none where it has no words, or more than a few lines. */
function headersIn(p: Paths): string[] {
  const path = join(p.folder, HEADERS);
  const text = existsSync(path) ? readFileSync(path, "utf8") : "";
  const lines = numbered(text);
  const none = text.split("\n").every((l) => BLANK.test(l));
  return none || lines.length > FEW.lines || size(lines) > FEW.size ? [] : [`${HEADERS}:`, ...lines, "", ...(text.split("\n").some(says) ? [SHOWN, ""] : [])];
}

function shownIn(p: Paths, all: number): Shown {
  const headers = headersIn(p);
  const { start, what, lines } = bodyIn(p, all - size(headers));
  const [then, body] = [headers.length === 0 ? [] : [HEADERS], start ? [] : [what]];
  const files = [...then, ...body].join(" and ");
  return {
    then: `${files === "" ? "" : `, then ${files}`}${start ? ` and the start of ${what}` : ""}`,
    lines: [...headers, ...lines],
  };
}

/** The body in at most `room`: whether only the `start` of its first file fits, and `what` is shown. */
function bodyIn(p: Paths, room: number): { readonly start: boolean; readonly what: string; readonly lines: string[] } {
  const paths = bodyUnder(p.folder);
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
  if (n === 0) return { start: true, what: first, lines: within(parts[0] ?? [], room, p.folder, paths) };
  const all = next === undefined;
  return {
    start: false,
    what: n === 1 ? first : all ? "every file of body/" : `the first ${n} files of body/`,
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
