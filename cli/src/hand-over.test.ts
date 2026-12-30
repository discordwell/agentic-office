// What is said once of a file before its work is called done, by ao pending as a turn ends and by a close, which then
// closes nothing the first time: the faults that this work's saves left in it, and the pages of a file that it made and
// nobody looked at. A fault the file came with, one mended since and another session's are nobody's to be told.
import { existsSync, readFileSync, utimesSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { deck, shape, title } from "../../calls/src/testing/decks.ts";
import { made } from "../../calls/src/testing/sheets.ts";
import { cell, file, grid, p } from "../../calls/src/testing/word-folder.ts";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { ao, folderOf, typed } from "./testing/kinds.ts";
import { textPdf } from "./testing/toc.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const as = (session: string, env: NodeJS.ProcessEnv = { PATH: "" }) => (...args: string[]) => runAo(args, { ...env, CLAUDE_CODE_SESSION_ID: session });
const faults = (text: string): string[] => text.split("\n").filter((l) => l.startsWith("- "));
const LONG = "The ferry carried fewer lorries than the winter before, and the quay stood empty on most Mondays";
const quay = (upper = "Lorries by month"): string =>
  written("Quay.pptx", deck([{ id: 256, shapes: title("The quay") + shape({ id: 8, name: "Upper", at: [1, 2, 3, 0.4], words: [upper] }) + shape({ id: 9, name: "Lower", at: [1, 6, 3, 0.4], words: ["At the gate"] }) }]));

test("a fault that a save left is handed over once, to the session that left it, unless a later save mended it", async () => {
  const [one, two] = [as("one"), as("two")];
  const path = quay();
  await one("open", path);
  typed(path, "Lorries by month", LONG);
  await one("save", path);
  await two("open", path);
  const pending = (id: string) => ao("pending", "--session", id);
  expect((await pending("two")).exit).toBe(0);
  const first = await pending("one");
  expect([first.exit, faults(first.text)]).toEqual([1, [expect.stringMatching(/^- slide 1, rectangle "The ferry carried .*: its words run \d\.\d\d in past their box\. In slides\/01.*\.md write `h \d\.\d\d`/u)]]);
  expect((await pending("one")).exit).toBe(0);
  typed(path, "At the gate", LONG);
  await one("save", path);
  typed(path, `${LONG}\n`, "Fewer lorries\n");
  await one("save", path);
  expect((await pending("one")).exit).toBe(0);
  // What the file came with is not this work's, and a stop let go counts as told.
  const old = quay(LONG);
  await one("open", old);
  typed(old, "The quay", "The slip");
  await one("save", old);
  typed(old, "At the gate", LONG);
  await one("save", old);
  expect((await ao("pending", "--session", "one", "--saving")).exit).toBe(0);
  expect([(await pending("one")).exit, (await one("close", old)).exit]).toEqual([0, 0]);
});

test("a save that closes points to the faults its receipt names, says those of an earlier save in full and closes at the next call", async () => {
  const path = written("Honey.xlsx", made({ Hives: [["Hive", "Jars", "Price"], ["Alder", 10, 4]] }));
  await ao("open", path);
  const sheet = join(folderOf(path), "sheets/Hives.md");
  const type = (line: string): void => writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${line}\n`);
  type("E2: =B2/D2");
  await ao("save", path);
  type("E3: =C2/D3");
  const save = await ao("save", path, "--close");
  expect([save.exit, existsSync(folderOf(path)), faults(save.text.slice(save.text.indexOf("Not closed yet: ")))]).toEqual([
    1,
    true,
    ['- above, under "Cells that now show an error": sheet "Hives", E3', expect.stringMatching(/^- sheet "Hives", E2: shows #DIV\/0! .* fill Hives!D2, or mend the formula of E2/u)],
  ]);
  expect((await ao("close", path)).exit).toBe(0);
});

test("what a Word file's saves left wrong is told at its line, though later saves touched other words: a table off the page, a field that points at nothing, words a row cuts off", async () => {
  const field = (instr: string, result: string): string => `<w:fldSimple w:instr=" ${instr} "><w:r><w:t>${result}</w:t></w:r></w:fldSimple>`;
  const caption = `<w:p><w:r><w:t xml:space="preserve">Table </w:t></w:r><w:bookmarkStart w:id="20" w:name="_Ref1"/>${field("SEQ Table \\* ARABIC", "1")}<w:bookmarkEnd w:id="20"/><w:r><w:t>: Fruit by shelf</w:t></w:r></w:p>`;
  const see = (to: string, words: string): string => `<w:p><w:r><w:t xml:space="preserve">${words} </w:t></w:r>${field(`REF ${to} \\h`, "1")}<w:r><w:t>.</w:t></w:r></w:p>`;
  const wide = '<w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/>';
  const exact = grid("", cell("18:30") + cell("Glazing"), cell("19:00") + cell("Firing")).replaceAll("<w:tr>", '<w:tr><w:trPr><w:trHeight w:val="330" w:hRule="exact"/></w:trPr>');
  const path = written("Fruit.docx", file(caption, grid(wide, cell("Low shelf") + cell("12")), see("_Ref1", "As Table"), see("_Ref9", "See"), exact, p("Count again after the frost.")));
  await ao("open", path);
  const save = (change: (l: string[]) => string[]) => {
    editBody(path, change);
    return ao("save", path);
  };
  await save((ls) => ls.filter((l) => !l.includes("Fruit by shelf")).join("\n").replace(/widths [^\]·]*pt/u, "widths 400 pt, 400 pt").replace("Glazing", "Glazing ¶ with a mask ¶ and gloves").split("\n"));
  await save((ls) => ls.map((l) => l.replace("after the frost", "after the first frost")));
  const at = (words: string): string => `line ${bodyLines(path).findIndex((l) => l.includes(words)) + 1}`;
  const said = faults((await ao("close", path)).text);
  expect(said).toHaveLength(3);
  for (const [where, what] of [[at("⟦table"), "its last column runs off the page"], [at("As Table"), "points at what a save took out"], [at("Glazing"), "Word cuts off its words below that"]] as const)
    expect(said.some((l) => l.includes(`${where}`) && l.includes(what)), `${where} ${what} in ${said.join("\n")}`).toBe(true);
});

test("a look-up whose row a save took out is told by the key to write, and nothing is once it is written", async () => {
  const look = (r: number) => ({ f: `VLOOKUP(B${r},Keepers!$A$2:$B$4,2,FALSE)`, v: r === 2 ? "Ada Quill" : "Bo Marsh" });
  const path = written("Hives.xlsx", made({ Keepers: [["No", "Keeper"], [1, "Ada Quill"], [2, "Ada QUILL"], [3, "Bo Marsh"]], Hives: [["Hive", "No", "Keeper"], ["H0", 1, look(2)], ["H1", 3, look(3)]] }));
  await ao("open", path);
  const change = async (sheet: string, edit: (text: string) => string): Promise<string[]> => {
    const at = join(folderOf(path), `sheets/${sheet}.md`);
    writeFileSync(at, edit(readFileSync(at, "utf8")));
    expect((await ao("save", path)).exit).toBe(0);
    return faults((await ao("close", path)).text);
  };
  expect(await change("Keepers", (t) => t.replace(/^.*Ada Quill.*\n/mu, ""))).toEqual([expect.stringMatching(/sheet "Hives", C2: shows #N\/A .* write 2 for 1 in B2 \("2 \| Ada QUILL" stayed\)\.$/u)]);
  expect(await change("Hives", (t) => t.replace(/^(2 \| H0 \| )1\b/mu, "$12").replace(/^B2: 1$/mu, "B2: 2"))).toEqual([]);
});

const drawing = () => cannedSoffice([textPdf([["Harvest supper"], ["Who brings what"]])]);
/** A Word file that this work makes, with words in it. */
async function letter(run: (...args: string[]) => ReturnType<typeof runAo>, name = "Supper.docx"): Promise<string> {
  const path = join(written("seed.txt", new Uint8Array()), "..", name);
  await run("new", path);
  editBody(path, (lines) => ["# Harvest supper", "Bring a plate and a chair.", ...lines]);
  return path;
}

test("a file that this work made is drawn by its first close, or at the turn's end, where nobody looked at it, and is closed by the next", async () => {
  const { env, sent } = drawing();
  const mine = as("supper", env);
  const path = await letter(mine);
  // While the folder holds edits its pages are not the last.
  expect((await mine("pending", "--session", "supper")).text).not.toContain("This is how they look");
  const held = await mine("save", path, "--close");
  expect(held.exit).toBe(1);
  expect(held.text).toMatch(/Not closed yet: Supper\.docx was made in this work and none of its pages was looked at\. This is how they look:[\s\S]*page-01\.png[\s\S]*page-02\.png/u);
  expect([(await mine("close", path)).exit, existsSync(`${path}.pages`)]).toEqual([0, false]);
  const next = await letter(mine, "Dinner.docx");
  await mine("save", next);
  const pending = await mine("pending", "--session", "supper");
  expect([pending.exit, pending.text.includes("page-01.png")]).toEqual([1, true]);
  expect((await mine("pending", "--session", "supper")).exit).toBe(0);
  const third = await letter(mine, "Tea.docx");
  await mine("save", third);
  const n = sent().length;
  expect([(await mine("pending", "--session", "supper", "--saving")).exit, (await mine("pending", "--session", "supper")).exit, sent().length]).toEqual([0, 0, n]);
});

test("a file that was looked at, that is empty, that was there before or that nothing here can draw is closed at once", async () => {
  const { env } = drawing();
  const run = as("supper", env);
  const looked = await letter(run);
  await run("save", looked);
  await run("look", looked);
  const page = join(`${looked}.pages`, "page-02.png");
  utimesSync(page, new Date(statSync(page).mtimeMs + 5000), statSync(page).mtime);
  const empty = join(looked, "..", "Empty.docx");
  await run("new", empty);
  const old = written("Old.docx", file(p("Rent rises in May.")));
  await run("open", old);
  typed(old, "May", "June");
  await run("save", old);
  for (const path of [looked, empty, old]) expect((await run("close", path)).text).toMatch(/^Closed: /u);
  const undrawn = await letter(ao);
  await ao("save", undrawn);
  expect((await ao("close", undrawn)).exit).toBe(0);
  // Over MCP the drawings come with the answer.
  const server = aoServer(env);
  const path = await letter((...args) => runAo(args, env));
  await server.service.call("save", { path });
  const held = await server.service.call("close", { path });
  expect([held.images?.length, (await server.service.call("close", { path })).text.startsWith("Closed: ")]).toEqual([2, true]);
  await server.close();
});
