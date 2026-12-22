// ao new <file.xlsx> --from <list.csv>, .tsv, or several: a workbook with a sheet for each list, its codes kept as
// the words they are and its numbers and plain dates made numbers and dates, with no other program. Every cell of the
// workbook is then read back and held against the file.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename, extname } from "node:path";
import { heldAgainst, isPlainList, listBook, listSaid, readList, readSettings, sheetSaid, tooBig, type ListRead } from "@agentic-office/service/ao/from-list";
import { sheetNames } from "@agentic-office/service/workbook";
import { splitFrom } from "./from-arg.ts";
import { freePath, isList } from "./old-forms.ts";
import { above } from "./open-print.ts";
import type { Asked, Said } from "./verbs.ts";
import { xlsxOpen } from "./xlsx/verbs.ts";

const refused = (text: string): Said => ({ exit: 2, text: `ao: ${text}` });
const NOTHING = "Nothing was made.";

/** Whether a file is a list ao reads itself: a .csv or .tsv, or one under a workbook's old name, as many programs save it. */
export const holdsList = (path: string): boolean =>
  isList(path) || (/\.xls$/iu.test(path) && existsSync(path) && isPlainList(new Uint8Array(readFileSync(path))));

interface Source {
  readonly path: string;
  /** What the person says of it after its name, as written. */
  readonly words: string;
  readonly read: ListRead;
}

/** One list read as it is asked to be, or why it cannot be. */
function sourceOf(arg: string): Source | string {
  const { path, words } = splitFrom(arg);
  const name = basename(path);
  if (!holdsList(path)) return `${name} is no .csv or .tsv, and a workbook is made of such lists alone, a sheet for each. ${NOTHING}`;
  if (!existsSync(path)) return `no file ${path}`;
  const settings = readSettings(words);
  if ("why" in settings) return `${name}: ${settings.why}. ${NOTHING}`;
  const bytes = new Uint8Array(readFileSync(path));
  const read = readList(bytes, /\.csv$/iu.test(path) ? "comma" : "tab", settings);
  if (read === null) return `${name} is no list in plain text, though its name says so: it is another program's file, or damaged. ${NOTHING}`;
  if (read.rows.length === 0) return `${name} is empty. ${NOTHING}`;
  const big = tooBig(read);
  return big === null ? { path, words: words.trim(), read } : `${name} does not fit a workbook: ${big}. ${NOTHING}`;
}

const listed = (lines: readonly string[]): string[] => lines.map((l) => `- ${l}`);

export async function newFromList(file: string, from: readonly string[], like: string | null, asked: Asked, env: NodeJS.ProcessEnv): Promise<Said> {
  const line = (setting: string, arg = from[0] ?? ""): string => {
    const { path, words } = splitFrom(arg);
    const all = [words.trim(), setting].filter((w) => w !== "").join(" · ");
    return `ao new "${freePath(file)}" --from ${from.map((f) => `"${f === arg && all !== "" ? `${path} · ${all}` : f}"`).join(" ")}`;
  };
  if (like !== null) return refused("--from and --like do not go together: a workbook of a list starts plain");
  if (extname(file).toLowerCase() !== ".xlsx")
    return refused(`${basename(splitFrom(from[0] ?? "").path)} is a list in plain text, and ao makes a workbook (.xlsx) from it: ${`ao new "${freePath(`${file.slice(0, file.length - extname(file).length)}.xlsx`)}" --from ${from.map((f) => `"${f}"`).join(" ")}`}`);
  if (existsSync(file)) return refused(`${file} is there already: ao open opens it`);
  const sources: Source[] = [];
  for (const arg of from) {
    const source = sourceOf(arg);
    if (typeof source === "string") return refused(source);
    sources.push(source);
  }
  const names = sheetNames(sources.map((s) => basename(s.path, extname(s.path))));
  const lists = sources.map((s, k) => ({ sheet: names[k] ?? "", read: s.read }));
  const book = listBook(lists);
  const held = heldAgainst(book, lists);
  if (held === null) return refused(`the workbook ao wrote does not open, so it was not kept. ${NOTHING}`);
  writeFileSync(file, book, { flag: "wx" });
  const opened = await xlsxOpen(file, asked, false, env);
  const whole = held.wrong.length === 0;
  const kept = sources.flatMap((s, k) => listSaid(s.read, (setting) => line(setting, from[k])));
  return above(
    [
      ...sources.map((s, k) => `${k === 0 ? `Made ${basename(file)} from` : "From"} ${basename(s.path)}: ${sheetSaid(names[k] ?? "", s.read)}.`),
      whole
        ? `All ${held.cells.toLocaleString("en-US")} cells were read back and hold what the file writes.`
        : `Of ${held.cells.toLocaleString("en-US")} cells, ${held.wrong.length} do not hold what the file writes: ${held.wrong.slice(0, 5).join(", ")}.`,
      ...(held.otherwise.length === 0 ? [] : [`${held.otherwise.length} of them show their number in another form: ${held.otherwise.slice(0, 3).join(", ")}${held.otherwise.length > 3 ? " and more" : ""}.`]),
      ...listed(kept),
      "",
    ],
    opened,
    opened.exit === 0 && !whole ? 1 : opened.exit,
  );
}
