// What a workbook's open prints: the guide, then the folder's files with their line numbers, whole while all fit in
// one command's output. Else each sheet in its head form (every line but a block's middle rows, which are named by
// their line numbers), in tab order while they fit, and the rest by their facts and headings, so the model reads the
// lines it needs by number or by a search.
import { withSigns } from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { workingLine } from "../working.ts";
import type { WorkbookLayout } from "./layout.ts";

/** Claude Code shows a command's output whole up to about 30,000 characters; open prints at most this many. */
const PRINTED = 28_000;
/** A block's rows printed at its start; its last row is printed too. */
const FIRST_ROWS = 5;
/** The most one sheet's head prints of lines that are not a block's rows. */
const HEAD_CHARS = 9_000;

const numbered = (lines: readonly string[], from = 1): string[] =>
  lines.map((l, k) => `${String(from + k).padStart(6)}\t${l}`);
const size = (lines: readonly string[]): number => lines.reduce((n, l) => n + l.length + 1, 0);
const linesOf = (text: string): string[] => text.replace(/\n$/u, "").split("\n");
const isRow = (l: string): boolean => /^\d+ \|/u.test(l) || /^\s+note on /u.test(l);

/** A run of row lines, its middle named by its line numbers when long. */
function rowRun(lines: readonly string[], k: number, end: number): string[] {
  const run = lines.slice(k, end + 1);
  if (run.length <= FIRST_ROWS + 3) return numbered(run, k + 1);
  const [a, z] = [k + FIRST_ROWS + 1, end];
  const rows = [lines[a - 1], lines[z - 1]].map((l) => /^(\d+) \|/u.exec(l ?? "")?.[1] ?? "?");
  return [
    ...numbered(run.slice(0, FIRST_ROWS), k + 1),
    `   ...\t(lines ${a} to ${z} hold rows ${rows[0]} to ${rows[1]}, a row a line: read the ones you need)`,
    ...numbered([run.at(-1) ?? ""], end + 1),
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
      out.push(...numbered([lines[k] ?? ""], k + 1));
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
  linesOf(text).flatMap((l, k) => (l.startsWith("#") ? numbered([l], k + 1) : []));

export function openedLines(p: Paths, layout: WorkbookLayout): string[] {
  const folder = p.folder;
  const text = (path: string): string => withSigns(layout.files.get(path)?.text ?? "");
  const whole = (path: string): string[] => [`${path}:`, ...numbered(linesOf(text(path))), ""];
  const guide = ["", text("README.md").trimEnd(), ""];
  const sheets = [...layout.sheets.keys()];
  const all = ["book.md", "names.md", ...sheets, "format.md", "charts.md"].flatMap(whole);
  if (size([...guide, ...all]) <= PRINTED)
    return [
      `${folder}/ holds the workbook as text. Its guide, README.md, follows, then every file of the folder.`,
      workingLine(p),
      ...guide,
      ...all,
    ];
  const lineCount = (path: string): string => `${path}: ${linesOf(text(path)).length} lines`;
  const parts = new Map<string, string[]>(
    sheets.map((path) => [
      path,
      [`${lineCount(path)}; its facts and headings:`, ...factsOf(text(path)), ""],
    ]),
  );
  const fixed = [...whole("book.md"), ...whole("names.md")];
  const used = (): number => size([...guide, ...fixed, ...[...parts.values()].flat()]);
  for (const path of sheets) {
    const head = [`${lineCount(path)}`, ...headOf(text(path)), ""];
    const was = parts.get(path) ?? [];
    if (used() - size(was) + size(head) <= PRINTED) parts.set(path, head);
  }
  const tail: string[] = [];
  for (const path of ["format.md", "charts.md"])
    tail.push(
      ...(used() + size(tail) + size(whole(path)) <= PRINTED
        ? whole(path)
        : [`${lineCount(path)}, not printed here`, ""]),
    );
  return [
    `${folder}/ holds the workbook as text. Its guide, README.md, follows, then the folder's files, the long ones in part, with their line numbers: read the lines you need from the files.`,
    workingLine(p),
    ...guide,
    ...fixed,
    ...[...parts.values()].flat(),
    ...tail,
  ];
}
