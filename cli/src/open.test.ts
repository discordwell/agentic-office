// What an open prints: under the length that a program shows whole, each file's guide before any file's text, and where
// to read what did not fit. The short form of a guide has its facts alone, and each edit that the full form shows as an
// example is one that a save writes.
import { spawnSync } from "node:child_process";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { bullets, deck, title } from "../../calls/src/testing/decks.ts";
import { each } from "../../calls/src/testing/each.ts";
import { pdf } from "../../calls/src/testing/pdf.ts";
import { made } from "../../calls/src/testing/sheets.ts";
import { file, p } from "../../calls/src/testing/word-folder.ts";
import { runAo } from "./cli.ts";
import { aoCommand } from "./going.ts";
import { limitOf } from "./limit.ts";
import { aoServer } from "./mcp.ts";
import { PRINTED } from "./open-print.ts";
import { builtAo } from "./testing/built.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, folderOf, KINDS, LET, onEachKind, put, typed } from "./testing/kinds.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const times = <T>(n: number, of: (k: number) => T): T[] => Array.from({ length: n }, (_, k) => of(k + 1));
const guide = (path: string): string => readFileSync(join(folderOf(path), "README.md"), "utf8").trimEnd();
const rows = (n: number, from = 0): Uint8Array => file(...times(n, (k) => p(`Row ${k + from} of the tiles by the kiln door`)));
/** Several files in one call, which the program's own way in opens one after the other. */
const together = (...args: string[]): ReturnType<typeof aoCommand> => aoCommand(["open", ...args], {}, limitOf({}));
/** Where an answer says to read on: a file and a line of it. */
const rests = (text: string): { file: string; line: number }[] => [...text.matchAll(/read on in (.+?\.md)(?: from line (\d+))?\.$/gmu)].map((m) => ({ file: m[1] ?? "", line: Number(m[2] ?? 1) }));

test("a long file of each kind prints under the bound, its guide first, and one that fits is whole", async () => {
  const LONG = [
    ["Rows.docx", rows(400)],
    ["Shelves.xlsx", made(Object.fromEntries(times(120, (k) => [`Shelf ${k}`, times(4, (r) => [`Tile ${r}`, r * k])])))],
    ["Kiln.pptx", deck(times(90, (k) => ({ id: 255 + k, shapes: title(`Glaze ${k} ${"held its colour in the winter firing, ".repeat(3)}`) + bullets("It cooled") })))],
    ["Log.pdf", pdf(times(700, (k) => [[`Page ${k} of the kiln log, on the glaze of that day`, 72, 700]]))],
  ] as const;
  await each(LONG, async (name, bytes) => {
    const path = written(name, bytes);
    const { exit, text } = await ao("open", path);
    expect([exit, text.length <= PRINTED, text.includes(guide(path).split("\n").slice(0, 8).join("\n"))]).toEqual([0, true, true]);
  });
  const { text } = await ao("open", written("Few.docx", rows(40)));
  expect([text.includes("Row 40 of"), text.includes("did not fit")]).toEqual([true, false]);
});

test("several files share one answer: every guide before any text, a kind's guide once, a short file whole, and the line to read on at", async () => {
  const long = [written("Rows.docx", rows(240)), written("More rows.docx", rows(240, 1000))];
  const paths = [...long, written("Shelves.xlsx", made({ Shelf: times(400, (r) => [`Tile ${r}`, r]) })), written("Few.pptx", deck([{ id: 256, shapes: title("The last word") }]))];
  const { exit, text } = await together(...paths);
  expect([exit, text.length <= PRINTED, text.includes("The last word")]).toEqual([0, true, true]);
  const at = paths.map((path) => text.indexOf(`\nFrom ${path}.ao/:\n`));
  expect(Math.min(...at)).toBeGreaterThan(Math.max(...[paths[0], paths[2], paths[3]].map((path) => text.indexOf(guide(path ?? "").split("\n")[4] ?? "?"))));
  expect(text).toContain("Its guide, README.md, is that of Rows.docx above, but for the lines that follow.");
  const read = rests(text).filter((r) => long.some((path) => r.file.startsWith(path)));
  expect(read.map((r) => r.file)).toEqual(long.map((path) => join(folderOf(path), "body.md")));
  for (const { file: of, line } of read) {
    const lines = readFileSync(of, "utf8").split("\n");
    expect([text.includes(lines[line - 2] ?? "?"), text.includes(lines[line - 1] ?? "")]).toEqual([true, false]);
  }
});

test("files opened together are all laid out, one that is not there named first, with the switches of the call for each", async () => {
  const paths = times(60, (k) => written(`Rows ${k}.docx`, rows(2)));
  const { exit, text } = await together("--track", `${paths[0]}.none.docx`, ...paths, "--author", "Odhran Kitto");
  expect([exit, text.length <= PRINTED]).toEqual([2, true]);
  expect(text).toMatch(/^ao: no file .+\.none\.docx\n/u);
  expect(text).toMatch(/\n\d+ more files are laid out, each in its own folder beside it/u);
  expect(paths.filter((path) => !guide(path).includes("Odhran Kitto"))).toEqual([]);
});

test("two opens in one shell call print into one answer, the second with what the first left room for", () => {
  const data = dirname(written("seed.txt", new Uint8Array()));
  const shell = (script: string, ...files: string[]): string =>
    spawnSync("/bin/sh", ["-c", `ao() { "${process.execPath}" "${builtAo()}" "$@"; }; ${script}`, "sh", ...files], { env: { ...process.env, AO_DATA: data }, encoding: "utf8" }).stdout;
  const paths = [written("Low.docx", rows(300)), written("High.docx", rows(300, 1000))] as const;
  const both = shell('ao open "$1"; ao open "$2"', ...paths);
  expect([both.length <= PRINTED + 400, both.includes(guide(paths[0])), both.includes(`${folderOf(paths[1])}/`)]).toEqual([true, true, true]);
  expect(both).toContain("Its guide, README.md, is that of Low.docx above, but for the lines that follow.");
});

test("a Word file's header of a few words is printed above the body with its number, and one with none or of many lines is named by the guide", async () => {
  const open = async (header: string): Promise<string> => (await ao("open", wordFile("Heron.docx", p("The heron stands in the reeds."), header))).text;
  const few = await open(p("Heron watch · 7 June 2032"));
  expect(few).toMatch(/\nheader-footer\.md:\n +1\t\{\w{6}\} \[section 1 · header\] Heron watch · 7 June 2032\n[\s\S]*\nbody\.md:\n +1\t/u);
  expect(few).toContain("The pages show these lines already: do not write them into the text as well");
  for (const header of [p(""), times(9, (k) => p(`Warden ${k}`)).join("")]) {
    const text = await open(header);
    expect([/^header-footer\.md:$/mu.test(text), /header-footer\.md, \d+ lines?/u.test(text)]).toEqual([false, true]);
  }
});

/** Whether the letters of `part` stand in `whole` in their order, a sentence's capital apart. */
function drawnFrom(part: string, whole: string): boolean {
  let k = 0;
  for (const c of whole.toLowerCase()) if (c === part.toLowerCase()[k]) k++;
  return k === part.length;
}

test("the short form of a guide has only lines of the whole one, is what --guide or AO_GUIDE asks for, and stays until another is", () =>
  onEachKind(async (kind) => {
    const path = put(kind);
    await ao("open", path);
    const whole = guide(path);
    const open = await ao("open", path, "--guide", "short");
    const short = guide(path);
    expect(open.text).toContain(short);
    // A PDF with nothing to fill in has no advice to leave out.
    if (kind !== "a PDF") expect(short.length).toBeLessThan(whole.length);
    expect(short.split("\n").filter((l) => !whole.split("\n").some((w) => drawnFrom(l, w)))).toEqual([]);
    typed(path, LET, "Dunmarrow Sailing 12");
    await ao("save", path);
    await ao("undo", path);
    await ao("open", path, "--fresh");
    expect(guide(path)).toBe(short);
    // Another form is taken while the folder holds an edit, which the next save writes.
    typed(path, LET, "Dunmarrow Sailing 12");
    await ao("open", path, "--guide", "full");
    expect(guide(path).startsWith(whole.split("\n")[0] ?? "?")).toBe(true);
    expect((await ao("save", path)).text).toMatch(/^Saved /u);
    await ao("close", path);
    await runAo(["open", path], { PATH: "", AO_GUIDE: "short" });
    expect(guide(path)).toBe(short);
  }));

test("a word that is no form of the guide is refused with the two there are, by the command, AO_GUIDE and MCP, and nothing is laid out or made", async () => {
  const path = put("a Word file");
  const other = join(dirname(path), "Rates.docx");
  const env = { PATH: "", AO_GUIDE: "brief" };
  for (const said of [await ao("open", path, "--guide", "brief"), await runAo(["new", other], env), await runAo(["open", path], env)])
    expect(said).toEqual({ exit: 2, text: expect.stringMatching(/takes short or full, not "brief"/u) });
  const server = aoServer(env);
  expect(await server.service.call("open", { path })).toMatchObject({ isError: true, text: expect.stringMatching(/takes short or full, not "brief"/u) });
  await server.close();
  expect([folderOf(path), other].map((f) => existsSync(f))).toEqual([false, false]);
  expect((await runAo(["open", path, "--guide", "short"], env)).exit).toBe(0);
});

/** The edits that a full guide shows: what its line above says of where it goes, and its lines. */
const examples = (text: string): { says: string; lines: string }[] => [...text.matchAll(/^(.+):\n```\n([\s\S]*?)\n```$/gmu)].map((m) => ({ says: m[1] ?? "", lines: m[2] ?? "" }));
const NAMED = /(?:^|[ `])((?:sheets|slides|body)\/.+?\.md|[a-z-]+\.md)(?=$|[ ,])/u;
const nameOf = (line: string): string => /^ *(\{[0-9a-z]{6}\})/u.exec(line)?.[1] ?? "";

/** Each edit that the guide shows written where it says and saved, one after the other; how many there were. */
async function followed(path: string): Promise<number> {
  let [at, after] = ["", ""];
  const all = examples(guide(path));
  for (const { says, lines } of all) {
    at = join(folderOf(path), NAMED.exec(says)?.[1] ?? at.slice(folderOf(path).length + 1));
    const text = existsSync(at) ? readFileSync(at, "utf8") : "";
    const head = /under `(## .+)`|under `(## )/u.exec(says)?.[1];
    const lined = (of: (l: string) => string[]): string => text.split("\n").flatMap(of).join("\n");
    if (/ (?:reads|has this [a-z ]+)$/u.test(says)) {
      expect(text.split("\n")).toContain(lines);
      continue;
    }
    const now = /new file/u.test(says)
      ? `${lines}\n`
      : nameOf(lines) !== ""
        ? lined((l) => [nameOf(l) === nameOf(lines) ? lines : l])
        : /on the line after it/u.test(says)
          ? lined((l) => (nameOf(l) === after ? [l, lines] : [l]))
          : /above its ⟦end of the document⟧/u.test(says)
            ? text.replace(/^.*⟦end of the document⟧$/mu, (end) => `${lines}\n${end}`)
            : head !== undefined
              ? lined((l) => (l === head ? [l, lines] : [l]))
              : `${text.trimEnd()}\n${lines}\n`;
    after = nameOf(lines) || after;
    writeFileSync(at, now);
    const save = await ao("save", path);
    expect([save.exit, save.text]).toEqual([0, expect.stringMatching(/^Saved (?![\s\S]*(?:now show an error|New ⚑|with no ink))/u)]);
  }
  return all.length;
}

test("each edit that the full guide shows on the file in hand is one that a save writes, and it names no colour or typeface to copy", async () => {
  const seed = dirname(written("seed.txt", new Uint8Array()));
  const paths = [...Object.values(KINDS).map(({ name, bytes }) => written(name, bytes)), ...["New.docx", "New.xlsx", "New.pptx"].map((name) => join(seed, name))];
  await each(paths.map((path) => [path.split("/").at(-1) ?? "", path] as const), async (name, path) => {
    if (name.startsWith("New")) await ao("new", path);
    await ao("open", path, "--guide", "full");
    expect(guide(path)).not.toMatch(/\b[0-9A-F]{6}\b|\b(?:Arial|Georgia|Cambria|Helvetica|Aptos)\b/u);
    expect(await followed(path)).toBeGreaterThan(0);
  });
});
