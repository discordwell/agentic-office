// The commands on a Word file: that each does its work, how it exits, and that the file it writes opens again as it was
// typed. What a save makes of each kind of line is told on folders in memory (calls/src/word).
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { cell, file, grid, itemOf, listed, p } from "@agentic-office/calls/testing/word-folder";
import { HEADING, para, partOf, replaced, run, tracked } from "@agentic-office/calls/testing/word";
import { runAo } from "./cli.ts";
import { bodyFiles, bodyLines, editBody, inserted, removeCopies, reopenedLines, written } from "./testing/files.ts";

afterEach(removeCopies);

const TIDES = file(p("Tides", HEADING), p("The quay is mended."), p("Rope", itemOf(1)), grid("", cell("Berth") + cell("4 m"), cell("Slip") + cell("2 m")), p("The gate is shut."));
/** A path for a new file, in a folder of its own. */
const free = (name: string): string => join(dirname(written("seed.txt", new Uint8Array())), name);
const bare = (line: string): string => line.replace(/\{[0-9a-z]{6}\} ?/gu, "").trimEnd();
const words = (path: string): string[] => bodyLines(path).map(bare).filter((l) => l !== "").slice(0, -1);
const xml = (path: string, part?: string): string => partOf(new Uint8Array(readFileSync(path)), part);
const changed = (was: string | RegExp, now: string) => (all: string[]): string[] => all.map((l) => l.replace(was, now));

it("open lays a Word file out, save writes what is typed there, undo takes it back, and each exits 0", async () => {
  const path = written("Tides.docx", TIDES);
  expect((await runAo(["open", path], {})).exit).toBe(0);
  editBody(path, (all) => inserted("quay is mended", "* A new crane", "* A new boom")(changed("shut", "open")(all)));
  const save = await runAo(["save", path], {});
  expect([save.exit, save.text]).toEqual([0, expect.stringContaining("Saved Tides.docx: 3 changes")]);
  expect((await reopenedLines(path)).map(bare).filter((l) => /crane|boom|gate/u.test(l))).toEqual(["- ⟨•⟩ A new crane", "- ⟨•⟩ A new boom", "The gate is open."]);
  expect((await runAo(["save", path], {})).text).toMatch(/^Nothing to save/u);
  expect((await runAo(["undo", path], {})).exit).toBe(0);
  expect(new Uint8Array(readFileSync(path))).toEqual(TIDES);
  expect(words(path)).toContain("The gate is shut.");
});

it("a save that writes nothing leaves the file's bytes, and one that writes a part writes that; both exit 1", async () => {
  const path = written("Tides.docx", TIDES);
  await runAo(["open", path], {});
  editBody(path, changed("The gate", "[Nosuch] The gate"));
  const none = await runAo(["save", path], {});
  expect([none.exit, none.text]).toEqual([1, expect.stringContaining("Not saved")]);
  expect(new Uint8Array(readFileSync(path))).toEqual(TIDES);
  editBody(path, changed("mended", "sound"));
  const part = await runAo(["save", path], {});
  expect([part.exit, part.text]).toEqual([1, expect.stringContaining("Some lines were not written")]);
  expect(xml(path)).toContain("The quay is sound.");
  expect(words(path)).toContain("[Nosuch] The gate is shut.");
});

it("save --track writes tracked changes, by the author named", async () => {
  const path = written("Tides.docx", TIDES);
  await runAo(["open", path], {});
  editBody(path, changed("mended", "sound"));
  expect((await runAo(["save", path, "--track", "--author", "Ann Teal"], {})).exit).toBe(0);
  expect(xml(path)).toMatch(/<w:del [^>]*w:author="Ann Teal"[^>]*>.*mended.*<w:ins [^>]*w:author="Ann Teal"/su);
});

it("a pending change made a comment, or that comment the change again, in a save that edits its line waits for the next save, which makes it", async () => {
  const path = written("Hall.docx", file(para(run("The hall is ") + tracked("del", 11, "20") + tracked("ins", 12, "25") + run(" crowns.")), p("End.")));
  const at = (): string => words(path).filter((l) => !l.startsWith("  ↳"))[0] ?? "";
  const marks = (): number => xml(path).match(/<w:(?:ins|del) [^>]*w:author="Tove Berg"/gu)?.length ?? 0;
  await runAo(["open", path], {});
  editBody(path, (all) => changed("crowns", "marks")(all.map((l) => (l.includes("pending deletion") ? l.replace("pending", "comment") : l))));
  expect([(await runAo(["save", path], {})).text, at(), marks()]).toEqual([expect.stringMatching(/^Saved Hall\.docx: 1 change/u), "The hall is 25 marks.", 2]);
  expect([(await runAo(["save", path], {})).exit, at(), marks()]).toEqual([0, "The hall is 20 marks.", 0]);
  editBody(path, (all) => changed("marks", "pounds")(all.map((l) => (/↳ .*comment.*suggested/u.test(l) ? l.replace("comment", "pending") : l))));
  expect([(await runAo(["save", path], {})).text, at(), marks()]).toEqual([expect.stringMatching(/^Saved Hall\.docx: 1 change/u), "The hall is 20 pounds.", 0]);
  expect([(await runAo(["save", path], {})).exit, at(), marks()]).toEqual([0, "The hall is 25 pounds.", 2]);
});

it("a picture typed as Markdown is refused, as a save puts none in, and the other lines are written", async () => {
  const path = written("Tides.docx", TIDES);
  await runAo(["open", path], {});
  editBody(path, (all) => inserted("quay is mended", "![The quay](quay.jpg)")(changed("shut", "open")(all)));
  const save = await runAo(["save", path], {});
  expect([save.exit, save.text]).toEqual([1, expect.stringContaining("a save puts no new picture in a Word file")]);
  expect(xml(path)).toContain("The gate is open.");
  expect(xml(path)).not.toMatch(/!|quay\.jpg/u);
});

it("new makes a file whose paper and language are those of its words, and says so", async () => {
  for (const [line, wide, language] of [["The shed is open to all members of the club.", "12240", "en-US"], ["Der Schuppen ist für die Mitglieder offen und der Schlüssel liegt in dem Kasten.", "11906", "de-DE"]] as const) {
    const path = free("Shed.docx");
    expect((await runAo(["new", path], {})).exit).toBe(0);
    editBody(path, ([first = "", ...rest]) => [first, "[Title] Shed", line, "| Tool | Price |", "| Rake | 12 |", ...rest]);
    const save = await runAo(["save", path], {});
    expect([save.exit, save.text]).toEqual([0, expect.stringMatching(/The page is (?:A4|US Letter), as /u)]);
    expect([/w:pgSz w:w="(\d+)"/u.exec(xml(path))?.[1], /<w:lang w:val="([^"]*)"/u.exec(xml(path, "/word/styles.xml"))?.[1]]).toEqual([wide, language]);
    expect(words(path).slice(0, 2)).toEqual(["[Title] Shed", line]);
  }
});

it("new --like makes a file with the other's styles and lists, whose words it has none of", async () => {
  // As another program writes it: a list by hand, with no style of its own for items.
  const own = listed(file(p("Pantry", HEADING), p("Jam", itemOf(7)), p("Salt", itemOf(7))), { 7: [["decimal", "%1.", 500]] });
  const like = written("Pantry.docx", replaced(replaced(own, "/word/styles.xml", (x) => x.replace(/<w:style [^>]*w:styleId="List(?:Bullet|Number)".*?<\/w:style>/gsu, "")), "/word/numbering.xml", (x) => x.replace(/<w:pStyle [^>]*>/gu, "")));
  const path = join(dirname(like), "Cellar.docx");
  const made = await runAo(["new", path, "--like", like], {});
  expect([made.exit, words(path).join("")]).toEqual([0, ""]);
  editBody(path, (all) => ["# Cellar", "1. Wine", "2. Oil", ...all.slice(-1)]);
  expect((await runAo(["save", path], {})).exit).toBe(0);
  expect(words(path)).toEqual(["# Cellar", "- ⟨1.⟩ Wine", "- ⟨2.⟩ Oil"]);
  const list = new RegExp(`<w:num w:numId="${/<w:numId w:val="(\d+)"/u.exec(xml(path))?.[1] ?? ""}"[^>]*><w:abstractNumId w:val="(\\d+)"`, "u").exec(xml(path, "/word/numbering.xml"))?.[1] ?? "";
  expect(xml(path, "/word/numbering.xml")).toMatch(new RegExp(`<w:abstractNum w:abstractNumId="${list}"(?:(?!</w:abstractNum>).)*w:left="500"`, "su"));
  expect(xml(path)).not.toMatch(/Pantry|Jam|Salt/u);
});

it("new --from Word files makes one of them, and leaves them as they were; one that is none stops it with nothing made", async () => {
  const one = written("One.docx", TIDES);
  const two = join(dirname(one), "Two.docx");
  writeFileSync(two, file(p("Second."), p("Rope", itemOf(2))));
  const path = join(dirname(one), "Whole.docx");
  const made = await runAo(["new", path, "--from", one, two], {});
  expect([made.exit, words(path).filter((l) => /Tides|Second|⟩/u.test(l))]).toEqual([0, ["# Tides", "- ⟨•⟩ Rope", "Second.", "- ⟨1.⟩ Rope"]]);
  expect(new Uint8Array(readFileSync(one))).toEqual(TIDES);
  const three = join(dirname(one), "Three.docx");
  writeFileSync(two, "no Word file");
  const none = await runAo(["new", three, "--from", one, two], {});
  expect([none.exit === 0, none.text, existsSync(three)]).toEqual([false, expect.stringContaining("Two.docx"), false]);
});

it("new --from an older file needs LibreOffice, says so and makes nothing; a file of today under an old name is given as it is", async () => {
  const old = written("Old.doc", new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...new Uint8Array(2048)]));
  const path = join(dirname(old), "New.docx");
  const none = await runAo(["new", path, "--from", old], { PATH: "" });
  expect([none.exit === 0, existsSync(path)]).toEqual([false, false]);
  writeFileSync(old, TIDES);
  expect((await runAo(["new", path, "--from", old], { PATH: "" })).exit).toBe(0);
  expect(new Uint8Array(readFileSync(path))).toEqual(TIDES);
});

it("a file that something else changed is laid out again as a first open lays it out, and an edit no save took stays", async () => {
  const path = written("Log.docx", file(p("Slipway", HEADING), p("The rope is new."), p("The gate is shut.")));
  await runAo(["open", path], {});
  editBody(path, changed("rope is new", "rope is old"));
  const long = Array.from({ length: 700 }, (_, k) => p(`Entry ${k} says who scrubbed the slipway that week, with what, and how long the tide gave them.`));
  writeFileSync(path, replaced(new Uint8Array(readFileSync(path)), "/word/document.xml", (x) => x.replace("<w:sectPr>", `${long.join("")}<w:sectPr>`)));
  const save = await runAo(["save", path], {});
  expect([save.exit, save.text]).toEqual([1, expect.stringContaining("changed on disk since the folder was laid out")]);
  await runAo(["open", path], {});
  expect([bodyFiles(path).length > 1, bodyFiles(path).includes("body.md")]).toEqual([true, false]);
  expect(words(path)).toContain("The rope is old.");
});

it("undo of the save that kept a table's last rows together takes that with it, so the next new row has it again", async () => {
  const rows = Array.from({ length: 8 }, (_, k) => cell(`Bed ${k}`) + cell(`${k + 2}`));
  const path = written("Beds.docx", file(p("Beds."), grid("", ...rows), p("End.")));
  const kept = (): boolean => xml(path).includes("<w:keepNext/>");
  await runAo(["open", path], {});
  for (let k = 0; k < 2; k++) {
    editBody(path, inserted("| Bed 7 |", `| Bed ${8 + k} | 9 |`));
    expect([(await runAo(["save", path], {})).exit, kept()]).toEqual([0, true]);
    expect([(await runAo(["undo", path], {})).exit, kept()]).toEqual([0, false]);
  }
});
