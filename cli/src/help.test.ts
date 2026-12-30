// What the command says of itself, through the program's own entry: its usage, one command's lines alone, its version,
// and what a call that it cannot take is answered with.
import { spawnSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { aoServer } from "./mcp.ts";
import { builtAo } from "./testing/built.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, folderOf, put } from "./testing/kinds.ts";

afterEach(removeCopies);

const MAIN = builtAo();
function entry(...args: string[]): { exit: number | null; lines: string[] } {
  const r = spawnSync(process.execPath, [MAIN, ...args], { encoding: "utf8" });
  return { exit: r.status, lines: r.stdout.trimEnd().split("\n") };
}
const VERBS = ["open", "save", "new", "undo", "bring", "look", "find", "close", "check", "pending", "mcp"];

test("--help and help print the usage, which has each command, and beside a command its lines alone, exit 0", () => {
  const usage = entry("--help");
  expect([usage.exit, usage.lines[0]?.startsWith("usage: ao open <file>")]).toEqual([0, true]);
  expect(VERBS.filter((v) => !usage.lines.some((l) => new RegExp(`^(?:usage:| {6}) ao ${v}\\b`, "u").test(l)))).toEqual([]);
  expect(entry("help")).toEqual(usage);
  expect(entry("nope", "--help")).toEqual(usage);
  for (const args of [["find", "--help"], ["help", "find"]]) {
    const { exit, lines } = entry(...args);
    expect([exit, lines.at(-1)]).toEqual([0, "ao --help prints every command."]);
    expect(lines.slice(0, -1).filter((l) => !/^(?:usage:| {6}) ao find <file/u.test(l))).toEqual([]);
  }
});

test("--version and version print the package's version, exit 0", () => {
  const { version } = JSON.parse(readFileSync(join(import.meta.dirname, "../../package.json"), "utf8")) as { version: string };
  expect([entry("--version"), entry("version")]).toEqual([{ exit: 0, lines: [version] }, { exit: 0, lines: [version] }]);
});

test("a call that is none of the usage's prints it, exit 2, and does nothing", async () => {
  const path = put("a Word file");
  expect(entry("nope", path)).toMatchObject({ exit: 2, lines: expect.arrayContaining([expect.stringMatching(/^usage: ao open/u)]) });
  const wrong = [["open"], ["open", path, "--discard"], ["open", path, "--nope"], ["save", path, "--guide", "short"], ["save", path, "--author", " "], ["close", path, "--track"], ["version", path], ["--version", "--track"], ["new", path.replace("Slips", "Rates"), "--from"]];
  for (const args of wrong) expect(await ao(...args), args.join(" ")).toEqual({ exit: 2, text: expect.stringMatching(/^(?:ao: .*\n)?usage: ao open/u) });
  expect([existsSync(folderOf(path)), existsSync(path.replace("Slips", "Rates"))]).toEqual([false, false]);
});

test("each command on a file that is not there, or of a kind that ao does not know, says so in one line, exit 2", async () => {
  const none = join(dirname(put("a deck")), "Rates.pptx");
  for (const verb of ["open", "save", "undo", "look", "close"]) {
    const { exit, text } = await ao(verb, none);
    expect([exit, text.split("\n").length, text.includes("Rates.pptx")], `${verb}: ${text}`).toEqual([verb === "close" ? 0 : 2, 1, true]);
  }
  const notes = written("notes.txt", new Uint8Array([65]));
  for (const verb of ["open", "save"]) expect(await ao(verb, notes)).toMatchObject({ exit: 2, text: expect.stringMatching(/\.docx[\s\S]*\.xlsx[\s\S]*\.pptx/u) });
  expect(existsSync(`${notes}.ao`)).toBe(false);
});

test("a new file of a source that its kind is not made of is refused with those it is, which the usage and MCP's new name too", async () => {
  const notes = written("notes.txt", new Uint8Array([65]));
  const book = join(dirname(notes), "Rates.xlsx");
  expect(await ao("new", book, "--from", notes)).toEqual({ exit: 2, text: expect.stringMatching(/^ao: --from makes a Word file \(\.docx\) from .* a workbook \(\.xlsx\) from a PDF's tables, an \.xls, \.ods, \.csv or \.tsv/u) });
  const list = book.replace(".xlsx", ".csv");
  expect(await ao("new", list)).toEqual({ exit: 2, text: `ao: a list is made of a workbook's sheet: ao new "${list}" --from "<book.xlsx> · sheet <name>"` });
  expect([book, list].map((f) => existsSync(f))).toEqual([false, false]);
  const usage = (await ao()).text.split("\n").filter((l) => l.includes("ao new")).join("\n");
  const { service, close } = aoServer({ PATH: "" });
  const tool = service.tools.find((t) => t.name === "new")?.description ?? "";
  for (const ending of [".doc", ".rtf", ".odt", ".xls", ".ods", ".ppt", ".odp", ".csv", ".tsv", ".pdf"]) expect([ending, usage.includes(ending), tool.includes(ending)]).toEqual([ending, true, true]);
  await close();
});
