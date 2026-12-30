// The files of a folder beside a document: those that somebody adds, takes out, writes over or damages, and how a save
// leaves them.
import { existsSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { each } from "../../calls/src/testing/each.ts";
import { para, partOf, run } from "../../calls/src/testing/word.ts";
import { bare, file, p, under, written as typedAs } from "../../calls/src/testing/word-folder.ts";
import { bodyFiles, removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, EACH_KIND, filesIn, folderOf, folderText, KINDS, LET, onEachKind, put, typed } from "./testing/kinds.ts";
import { openedOn, savedOn, textIn } from "./testing/word-saved.ts";

afterEach(removeCopies);

const entry = (n: number): string => `Entry ${n} of the slip's log gives the hour, the tide and the number of boats on the rails, and who was on watch.`;
const entries = (from: number, count = 80): string[] => Array.from({ length: count }, (_, k) => entry(from + k));
const head = (title: string): string => para(run(title), { props: '<w:pStyle w:val="Heading1"/>' });
const [SPRING, SUMMER, AUTUMN] = [["Spring", ...entries(100)], ["Summer", ...entries(200)], ["Autumn", ...entries(300)]];
const partsOf = (...parts: readonly (readonly string[])[]): Uint8Array => file(...parts.flatMap(([title = "", ...lines]) => [head(title), ...lines.map((l) => p(l))]));
const LOG = partsOf(SPRING, SUMMER, AUTUMN);
const FILES = ["body/01-spring.md", "body/02-summer.md", "body/03-autumn.md"];
const words = (bytes: Uint8Array): string[] =>
  [...partOf(bytes).matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(([x]) => [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("")).filter((t) => t !== "");
const unnamed = (text: string): string => text.split("\n").filter((l) => !l.includes("⟦end")).map(bare).join("\n");
const without = (path: string, ...names: string[]): void => names.forEach((name) => rmSync(join(folderOf(path), name)));
const write = (path: string, name: string, text: string): void => writeFileSync(join(folderOf(path), name), text);

test("a file of the writer's own in body/ stands where its name sorts, body.md alone is the whole text, and header.md and footer.md are the first section's", async () => {
  await each([["body/03a-winter.md", 243], ["body/01a-winter.md", 81], ["body/00-winter.md", 0]], async (name, at) => {
    const path = await openedOn(LOG);
    expect(bodyFiles(path)).toEqual(FILES);
    write(path, name, "# Winter\nThe slip is shut.\n");
    const s = await savedOn(path);
    expect([s.exit, words(s.bytes)]).toEqual([0, [...SPRING, ...SUMMER, ...AUTUMN].toSpliced(at, 0, "Winter", "The slip is shut.")]);
    expect([s.said.includes(`among the files of the text: ${name}.`), existsSync(join(folderOf(path), name))]).toEqual([true, false]);
  });
  const path = await openedOn(LOG);
  const whole = FILES.map((f) => textIn(path, f)).join("").replace(entry(203), "Entry 203 was lost.");
  without(path, ...FILES);
  write(path, "body.md", whole);
  write(path, "header.md", "Kept at the slip\n");
  write(path, "footer.md", "Page ⟦field PAGE⟧\n");
  const s = await savedOn(path);
  expect(words(s.bytes)).toEqual([...SPRING, ...SUMMER, ...AUTUMN].map((l) => l.replace(entry(203), "Entry 203 was lost.")));
  expect(s.text("header-footer.md")).toMatch(/\[section 1 · header[^\]]*\] Kept at the slip[\s\S]*\[section 1 · footer[^\]]*\] Page ⟦field PAGE/u);
});

test("any other file of the writer's own is named with where its words go, and nothing is closed over it", async () => {
  const where: Readonly<Partial<Record<(typeof EACH_KIND)[number], readonly [string, string]>>> = {
    "a Word file": ["comments.md", '↳ comment on "the words": your comment'],
    "a deck": ["notes.md", "Write a slide's speaker notes in its own file"],
    "a PDF": ["comments.md", "notes.md"],
  };
  for (const [kind, [name, told]] of Object.entries(where)) {
    const path = put(kind as (typeof EACH_KIND)[number]);
    await ao("open", path);
    write(path, name, "Ask who was on watch.\n");
    const s = await ao("save", path, "--close");
    expect([kind, s.exit, textIn(path, name)]).toEqual([kind, 1, "Ask who was on watch.\n"]);
    expect(s.text).toContain(`Not read: ${name}, no file of this folder`);
    expect(s.text).toContain(told);
  }
});

test("the text of a file that was taken out of body/ stands once where another file holds it, and goes where none does", async () => {
  const [one, two, three] = FILES as [string, string, string];
  const all = [...SPRING, ...SUMMER, ...AUTUMN];
  const gone = `is taken out, but for what stands in another file: ${two}.`;
  await each<string, (path: string) => void, readonly string[], string>([
    ["held by another file", (at) => (write(at, one, textIn(at, one) + textIn(at, two)), without(at, two)), all, ""],
    ["held there without names", (at) => (write(at, one, textIn(at, one) + unnamed(textIn(at, two))), without(at, two)), all, ""],
    ["all typed in the first", (at) => (write(at, one, FILES.map((f) => unnamed(textIn(at, f))).join("")), without(at, two, three)), all, ""],
    ["held before the first", (at) => (write(at, one, textIn(at, two) + textIn(at, one)), without(at, two)), [...SUMMER, ...SPRING, ...AUTUMN], ""],
    ["held nowhere", (at) => without(at, two), [...SPRING, ...AUTUMN], gone],
    ["other words in its place", (at) => (without(at, two), write(at, "body/02-short.md", "# Summer\nThe slip was shut.\n")), [...SPRING, "Summer", "The slip was shut.", ...AUTUMN], ""],
    ["no file left at all", (at) => without(at, ...FILES), all, "put back as the document has it"],
    ["every line without its name", (at) => FILES.forEach((f) => write(at, f, unnamed(textIn(at, f)))), all, "no change was needed"],
  ], async (_, change, text, told) => {
    const path = await openedOn(LOG);
    change(path);
    const s = await savedOn(path);
    expect([s.exit, words(s.bytes)]).toEqual([0, text]);
    expect(s.said).toContain(told);
    if (told.startsWith("put back")) expect(bodyFiles(path)).toEqual(FILES);
  });
});

test("after a save the folder is the one that an open of the saved file lays out, however the text is parted then; a refused line's file stays as typed", async () => {
  const folder = (path: string): Map<string, string> => new Map(filesIn(path).map((f) => [f.slice(folderOf(path).length + 1), readFileSync(f, "utf8").replaceAll(/\{[0-9a-z]{6}\}/gu, "{}")]));
  const fresh = async (path: string): Promise<Map<string, string>> => folder(await openedOn(bytesAt(path)));
  const NEW = `${entry(150)} ${entry(151)}`;
  const rota = partsOf(["Rota", ...entries(400, 250)], ["Tools", ...entries(800, 8)]);
  const rotaFiles = ["body/01-rota.md", "body/01-rota.2.md", "body/01-rota.3.md", "body/02-tools.md"];
  const before = await openedOn(rota);
  const last = textIn(before, "body/01-rota.md").trimEnd().split("\n").at(-1) ?? "";
  const long = await savedOn(before, { "body/01-rota.md": under(entry(410), NEW) });
  expect(long.text("body/01-rota.2.md")).toContain(last);
  expect([long.exit, bodyFiles(long.path).sort()]).toEqual([0, [...rotaFiles].sort()]);
  expect(folder(long.path)).toEqual(await fresh(long.path));
  // Past the size of one file the text is parted, and back under it, by an undo or a save, it is one again.
  const short = partsOf(["Rota", ...entries(400, 40)], ["Tools", ...entries(800, 20)]);
  const grown = await savedOn(await openedOn(short), under(entry(410), ...entries(900, 60)));
  expect([bodyFiles(grown.path).length > 1, grown.said.includes("No longer in the folder: body.md.")]).toEqual([true, true]);
  expect(folder(grown.path)).toEqual(await fresh(grown.path));
  const back = await savedOn(grown.path, (l) => l.filter((x) => !/Entry 9\d\d/u.test(x)));
  expect([bodyFiles(back.path), folder(back.path)]).toEqual([["body.md"], await fresh(back.path)]);
  // A line that is refused is left in its file, whose other lines and names stay.
  const held = await savedOn(await openedOn(rota), { "body/01-rota.md": under(entry(410), NEW), "body/02-tools.md": typedAs([entry(803), `${entry(803)} ⟦page break⟧`]) });
  expect([held.exit, held.text("body/02-tools.md").includes(`${entry(803)} ⟦page break⟧`), words(held.bytes).includes(NEW)]).toEqual([1, true, true]);
  const [mine, other] = [folder(held.path), await fresh(held.path)];
  for (const m of [mine, other]) m.delete("body/02-tools.md");
  expect(mine).toEqual(other);
});

/** Every file of the folder, ao's own too, with words written for others byte for byte, but in no name of a line. */
function everywhere(path: string, was: RegExp, now: string): void {
  for (const e of readdirSync(folderOf(path), { recursive: true, withFileTypes: true })) {
    if (!e.isFile()) continue;
    const at = join(e.parentPath, e.name);
    const text = readFileSync(at, "latin1");
    const to = text.replace(was, now);
    if (to === text) continue;
    rmSync(at);
    writeFileSync(at, to, "latin1");
  }
}

test("a replace over every file of the folder, ao's own too, is saved and taken back", () => onEachKind(async (kind) => {
  const path = put(kind);
  await ao("open", path);
  everywhere(path, /Skelby/gu, "Dunmarrow");
  expect((await ao("save", path)).exit).toBe(0);
  everywhere(path, /(?<!\{\w{0,5})12/gu, "14");
  expect((await ao("save", path)).exit).toBe(0);
  expect((await ao("undo", path)).exit).toBe(0);
  const fresh = written(KINDS[kind].name, bytesAt(path));
  await ao("open", fresh);
  expect([folderText(fresh).includes("Dunmarrow Sailing 12"), folderText(fresh).includes("Sailing 14")]).toEqual([true, false]);
}));

test("a folder whose own state is damaged or gone is never saved from, nor taken away, and --fresh lays it out anew", () => onEachKind(async (kind) => {
  const path = put(kind);
  await ao("open", path);
  typed(path, LET, "Dunmarrow Sailing 12");
  const state = join(folderOf(path), ".state");
  for (const name of readdirSync(state).filter((n) => n.endsWith(".json"))) writeFileSync(join(state, name), '{"schema": 1, "words": "Skelby"');
  for (const verb of ["save", "close"]) {
    const r = await ao(verb, path);
    expect([verb, r.exit, r.text.includes("was changed by something other than ao"), r.text.includes(`ao open "${KINDS[kind].name}" --fresh`)]).toEqual([verb, 1, true, true]);
  }
  expect([folderText(path).includes("Dunmarrow"), bytesAt(path)]).toEqual([true, KINDS[kind].bytes]);
  expect([(await ao("open", path, "--fresh")).exit, folderText(path).includes(LET)]).toEqual([0, true]);
  rmSync(state, { recursive: true });
  expect([(await ao("open", path, "--fresh")).exit, (await ao("close", path)).exit]).toEqual([0, 0]);
}));
