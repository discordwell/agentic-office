// Each line the agent typed in the wrong file of a workbook's folder, put in the file its kind goes in, in the folder
// itself, so that every step of the save, and the folder where the line is not written, read it there: `A1:C4: table
// Fees` typed in a sheet's file goes under the sheet's heading in format.md. An empty line stands where it was, so the
// lines under it keep their numbers. Said once, with the place.
import {
  fromFormatFile,
  fromSheetFile,
  givenBy,
  lookAsText,
  setUpPut,
  withBookWords,
  withoutLetters,
  type Elsewhere,
} from "@agentic-office/service/ao/xlsx";
import type { Paths } from "@agentic-office/host/state";
import { putText } from "../laid.ts";
import { nowText } from "./folder.ts";
import { bookRead } from "./file-sheets.ts";
import { sheetPath, type WorkbookLayout } from "./layout.ts";

interface Moved extends Elsewhere {
  readonly from: string;
  readonly line: number;
  readonly typed: string;
  readonly sheet: string;
}

const SHEET = /^sheets\/[^/]+\.md$/u;
const headOf = (line: string): string | null => /^## (.+)$/u.exec(line.trim())?.[1]?.trim() ?? null;

/** Moves such lines of the changed files; what the receipt says of them, and of words that may be a look. */
export function linesPut(p: Paths, now: WorkbookLayout, changed: readonly string[]): string[] {
  const texts = new Map<string, string[]>();
  const linesOf = (path: string): string[] => {
    const held = texts.get(path) ?? (nowText(p, path) ?? "").replace(/\n$/u, "").split("\n");
    texts.set(path, held);
    return held;
  };
  const setUp = changed.includes("book.md") ? setUpsPut(p, now) : [];
  const { nameOf } = bookRead(now, changed, (path) => nowText(p, path));
  const files = changed.filter((path) => (SHEET.test(path) || path === "format.md") && nowText(p, path) !== null);
  const lettered = files.filter((path) => SHEET.test(path)).flatMap((path) => lettersPut(path, linesOf(path), now, (f) => now.sheets.get(f)?.name ?? nameOf(f)));
  const read = files.map((path) => readFile(path, linesOf(path), now, (f) => now.sheets.get(f)?.name ?? nameOf(f)));
  const moved = read.flatMap((r) => r.moved);
  if (moved.length > 0 || lettered.length > 0) {
    for (const m of moved) linesOf(m.from)[m.line - 1] = m.place === "format.md" && m.from === m.place ? m.text : "";
    // A file the moved lines ended is as it was before them.
    for (const m of moved) if (m.from !== m.place) append(linesOf(m.from));
    for (const m of moved) if (m.from !== m.place) put(m, linesOf);
    for (const [path, lines] of texts) putText(p.folder, path, `${lines.join("\n")}\n`);
  }
  return [...setUp, ...lettered, ...said(moved.filter((m) => m.from !== m.place)), ...read.flatMap((r) => r.notes)];
}

/** A sheet's file with its lines of column letters empty; what is said of them. */
function lettersPut(path: string, lines: string[], now: WorkbookLayout, nameOf: (path: string) => string): string[] {
  const put = withoutLetters(lines, now.sheets.get(path));
  if (put.lines.every((l, k) => l === lines[k])) return [];
  lines.splice(0, lines.length, ...put.lines);
  const [one, more] = put.read;
  return one === undefined ? [] : [`${nameOf(path)}: line${more === undefined ? "" : "s"} ${put.read.join(", ")}, column letters over the rows, read as no cells`];
}

/** The lines of book.md that set up a sheet and are no sheet's own, put on the sheet's line; what is said of them. */
function setUpsPut(p: Paths, now: WorkbookLayout): string[] {
  const text = nowText(p, "book.md");
  if (text === null) return [];
  const laid = new Set((now.files.get("book.md")?.text ?? "").split("\n"));
  const typed = text.replace(/\n$/u, "").split("\n");
  const { lines, put } = setUpPut(typed, (name) => laid.has(name) || nowText(p, sheetPath(name)) !== null);
  if (put.length === 0) return [];
  append(lines);
  putText(p.folder, "book.md", `${lines.join("\n")}\n`);
  const places = Map.groupBy(put, (x) => x.sheet);
  return [...places].map(
    ([sheet, of]) => `Read on the line of ${sheet} in book.md, where how it shows and prints goes: ${of.map((x) => `line ${x.line} (${x.typed})`).join("; ")}`,
  );
}

/** The lines of one file that the layout did not hold and that go elsewhere. */
function readFile(
  path: string,
  lines: readonly string[],
  now: WorkbookLayout,
  nameOf: (path: string) => string,
): { readonly moved: Moved[]; readonly notes: string[] } {
  const laid = new Set((now.files.get(path)?.text ?? "").split("\n"));
  const moved: Moved[] = [];
  const notes: string[] = [];
  let sheet = path === "format.md" ? null : nameOf(path);
  const given = path === "format.md" ? undefined : givenBy(lines, now.sheets.get(path));
  for (const [k, typed] of lines.entries()) {
    if (path === "format.md") sheet = headOf(typed) ?? sheet;
    if (sheet === null || typed.trim() === "" || /^\s*#/u.test(typed) || laid.has(typed)) continue;
    const to = path === "format.md" ? fromFormatFile(typed) : fromSheetFile(typed, given);
    if (to !== null) moved.push({ ...to, from: path, line: k + 1, typed: typed.trim(), sheet });
    const text = path === "format.md" || to !== null ? null : textSaid(path, k + 1, typed, sheet);
    if (text !== null) notes.push(text);
  }
  return { moved, notes };
}

/** What is said of a cell line that writes a look's word into its cell, or, after a ', cells between bars as one text. */
function textSaid(path: string, line: number, typed: string, sheet: string): string | null {
  const look = lookAsText(typed);
  if (look !== null)
    return `${path} line ${line}: ${look.at} now says "${look.word}": where its look was meant, write \`${look.at}: ${look.word}\` under ## ${sheet} in format.md, and the cell's text back here`;
  const [, col = "", row = "", cells = ""] = /^([A-Z]{1,3})(\d+): '(.*[^\\] \| .*)$/iu.exec(typed.trim()) ?? [];
  return cells === ""
    ? null
    : `${path} line ${line}: ${col.toUpperCase()}${row} holds "${cells}" as one text, as the ' it starts with keeps all of it: cells side by side are a row's line, \`${row} | '${cells}\``;
}

/** The line put in its file: on its sheet's line of book.md, or last under its sheet's heading, or in its file. */
function put(m: Moved, linesOf: (path: string) => string[]): void {
  if (m.place === "sheet") return void append(linesOf(sheetPath(m.sheet)), m.text);
  const lines = linesOf(m.place);
  if (m.place === "book.md") {
    const at = lines.findIndex((l) => l.replace(/^\d+\.\s+/u, "").split(" · ")[0]?.trim() === m.sheet);
    if (at < 0) append(lines, `${m.sheet} · ${m.text}`);
    else lines[at] = withBookWords(lines[at] ?? "", m.text);
    return;
  }
  const head = lines.findIndex((l) => headOf(l) === m.sheet);
  if (head < 0) return void append(lines, "", `## ${m.sheet}`, m.text);
  const next = lines.findIndex((l, k) => k > head && headOf(l) !== null);
  let end = next < 0 ? lines.length : next;
  while (end > head + 1 && lines[end - 1]?.trim() === "") end--;
  lines.splice(end, 0, m.text);
}

const append = (lines: string[], ...more: readonly string[]): void => {
  while (lines.length > 0 && lines.at(-1)?.trim() === "") lines.pop();
  lines.push(...more);
};

const HOLDS: { readonly [P in Elsewhere["place"]]: (sheet: string) => string } = {
  "format.md": (s) => `format.md under ## ${s}, where looks, tables, widths and rules go`,
  "book.md": (s) => `book.md on the line of ${s}, where how a sheet shows and prints goes`,
  "charts.md": (s) => `charts.md under ## ${s}, where charts go`,
  sheet: (s) => `${sheetPath(s)}, where cells go`,
};

function said(moved: readonly Moved[]): string[] {
  const places = Map.groupBy(moved, (m) => HOLDS[m.place](m.sheet));
  return [...places].map(
    ([place, lines]) => `Read in ${place}: ${lines.map((m) => `${m.from} line ${m.line} (${m.typed})`).join("; ")}`,
  );
}
