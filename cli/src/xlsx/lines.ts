// What a workbook's open prints: the guide, then the folder's files with their line numbers, whole while all fit in
// one command's output. Else each sheet in its head form (every line but a block's middle rows, which are named by
// their line numbers), in tab order while they fit, and the rest by their facts and headings, so the model reads the
// lines it needs by number or by a search.
import { strayLine } from "@agentic-office/service/ao";
import { withSigns } from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { numbered, openedSaid, size, within, type Shown } from "../open-print.ts";
import type { Said } from "../verbs.ts";
import { workingLine } from "../working.ts";
import type { WorkbookLayout } from "@agentic-office/service/folder/xlsx";

/** A block's rows printed at its start; its last row is printed too. */
const FIRST_ROWS = 5;
/** The most one sheet's head prints of lines that are not a block's rows. */
const HEAD_CHARS = 9_000;

const numberedFrom = (lines: readonly string[], from: number): string[] =>
  lines.map((l, k) => `${String(from + k).padStart(6)}\t${l}`);
const linesOf = (text: string): string[] => text.replace(/\n$/u, "").split("\n");
const isRow = (l: string): boolean => /^\d+ \|/u.test(l) || /^\s+(?:note|link) on /u.test(l);

/** A run of row lines, its middle named by its line numbers when long. */
function rowRun(lines: readonly string[], k: number, end: number): string[] {
  const run = lines.slice(k, end + 1);
  if (run.length <= FIRST_ROWS + 3) return numberedFrom(run, k + 1);
  const [a, z] = [k + FIRST_ROWS + 1, end];
  const rows = [lines[a - 1], lines[z - 1]].map((l) => /^(\d+) \|/u.exec(l ?? "")?.[1] ?? "?");
  return [
    ...numberedFrom(run.slice(0, FIRST_ROWS), k + 1),
    `   ...\t(lines ${a} to ${z} hold rows ${rows[0]} to ${rows[1]}, a row a line: read the ones you need)`,
    ...numberedFrom([run.at(-1) ?? ""], end + 1),
  ];
}

/** A sheet's lines with each block's middle rows left out, and past HEAD_CHARS the rest named by line numbers. */
function headOf(text: string): string[] {
  const lines = linesOf(text);
  const out: string[] = [];
  let k = 0;
  while (k < lines.length) {
    if (size(out) > HEAD_CHARS) {
      out.push(
        `   ...\t(lines ${k + 1} to ${lines.length} not printed here: read the ones you need)`,
      );
      break;
    }
    if (!isRow(lines[k] ?? "")) {
      out.push(...numberedFrom([lines[k] ?? ""], k + 1));
      k++;
      continue;
    }
    let end = k;
    while (end + 1 < lines.length && isRow(lines[end + 1] ?? "")) end++;
    out.push(...rowRun(lines, k, end));
    k = end + 1;
  }
  return out;
}

/** A sheet's `#` lines alone, with their line numbers. */
const factsOf = (text: string): string[] =>
  linesOf(text).flatMap((l, k) => (l.startsWith("#") ? numberedFrom([l], k + 1) : []));

function shownIn(p: Paths, layout: WorkbookLayout, room: number): Shown {
  const text = (path: string): string => withSigns(layout.files.get(path)?.text ?? "");
  const whole = (path: string): string[] => [`${path}:`, ...numbered(text(path)), ""];
  const sheets = [...layout.sheets.keys()];
  const paths = ["book.md", "names.md", ...sheets, "format.md", "charts.md"];
  const all = paths.flatMap(whole);
  if (size(all) <= room) return { then: ", then every file of the folder", lines: all };
  const lineCount = (path: string): string => `${path}: ${linesOf(text(path)).length} lines`;
  const parts = new Map<string, string[]>(
    sheets.map((path) => [
      path,
      [`${lineCount(path)}; its facts and headings:`, ...factsOf(text(path)), ""],
    ]),
  );
  const fixed = [...whole("book.md"), ...whole("names.md")];
  let used = size([...fixed, ...[...parts.values()].flat()]);
  for (const path of sheets) {
    const head = [`${lineCount(path)}`, ...headOf(text(path)), ""];
    const more = size(head) - size(parts.get(path) ?? []);
    if (used + more > room) continue;
    parts.set(path, head);
    used += more;
  }
  const tail: string[] = [];
  for (const path of ["format.md", "charts.md"])
    tail.push(
      ...(used + size(tail) + size(whole(path)) <= room
        ? whole(path)
        : [`${lineCount(path)}, not printed here`, ""]),
    );
  return {
    then: ", then the folder's files, the long ones in part, with their line numbers: read the lines you need from the files",
    lines: within([...fixed, ...[...parts.values()].flat(), ...tail], room, p.folder, paths),
  };
}

export function bookOpened(p: Paths, layout: WorkbookLayout, ...first: readonly string[]): Said {
  const stray = strayLine(layout.model);
  return openedSaid({
    kind: "xlsx",
    name: p.name,
    folder: p.folder,
    first,
    holds: `${p.folder}/ holds the workbook as text.`,
    working: workingLine(p),
    guide: withSigns(layout.files.get("README.md")?.text ?? "").trimEnd(),
    text: (room) => shownIn(p, layout, room),
    last: stray === null ? [] : ["", stray],
  });
}
