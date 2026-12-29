// A deck through ao's command line: what each command answers and leaves on the disk. What a line of the folder says and
// does is tested on the folder in memory (calls/src/deck/folder-*.test.ts).
import { existsSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { gunzipSync } from "node:zlib";
import { afterEach, expect, test } from "vitest";
import { pngOf } from "@agentic-office/bench/generator/pptx";
import { deckOf, harbour, title, textBox, withPart } from "@agentic-office/calls/testing/deck";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { heavyPdf } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);
afterEach(removeCanned);

type Said = { readonly exit: number; readonly text: string };
const ao = (...args: string[]): Promise<Said> => runAo(args, { PATH: "" });
const slides = (file: string): string[] => readdirSync(join(`${file}.ao`, "slides")).sort();
const at = (file: string, n: number): string => join(`${file}.ao`, "slides", slides(file)[n - 1] ?? "");
const text = (path: string): string => readFileSync(path, "utf8");
const bytes = (path: string): Uint8Array => new Uint8Array(readFileSync(path));
function edit(path: string, from: string | RegExp, to: string): void {
  const was = text(path);
  if (was.replace(from, to) === was) throw new Error(`${String(from)} is not in ${path}`);
  writeFileSync(path, was.replace(from, to));
}
async function opened(from: Uint8Array = harbour()): Promise<string> {
  const file = written("Quay.pptx", from);
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
/** Slide n as a copy of the file opened afresh has it. */
async function again(file: string, n: number): Promise<string> {
  const copy = copied(file, "Copy.pptx");
  expect((await ao("open", copy)).exit).toBe(0);
  return text(at(copy, n));
}

test("open lays a deck out as deck.md, theme.md and a file a slide, and a save of nothing leaves the file alone", async () => {
  const file = await opened();
  expect([readdirSync(`${file}.ao`).filter((f) => /^(?:README|deck|theme)\.md$/u.test(f)).sort(), slides(file).map((s) => s.slice(0, 3))]).toEqual([["README.md", "deck.md", "theme.md"], ["01-", "02-", "03-"]]);
  const save = await ao("save", file);
  expect([save.exit, /^Nothing to save/u.test(save.text), Buffer.from(harbour()).equals(bytes(file))]).toEqual([0, true, true]);
});

test("save writes the folder's changes into the file, says each by its line, and undo takes the last one back", async () => {
  const file = await opened();
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  const save = await ao("save", file);
  expect([save.exit, save.text.includes(`slides/${slides(file)[0] ?? ""} line`), /by 4%/u.test(save.text), (await again(file, 1)).includes("Fees rise by 4%")]).toEqual([0, true, true, true]);
  const undo = await ao("undo", file);
  expect([undo.exit, Buffer.from(harbour()).equals(bytes(file)), text(at(file, 1)).includes("Fees rise by 3%")]).toEqual([0, true, true]);
  expect((await ao("undo", file)).text).toMatch(/^Nothing to undo/u);
});

test("a line that save cannot write ends it with 1, stands in the folder as typed, and holds up no other line", async () => {
  const file = await opened();
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  const typed = '# slide · layout "No such layout"\ntitle: A slide\n';
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), typed);
  const save = await ao("save", file);
  expect([save.exit, save.text.includes("slides/01a.md line 1: not written"), text(join(`${file}.ao`, "slides/01a.md")), (await again(file, 1)).includes("Fees rise by 4%")]).toEqual([1, true, typed, true]);
});

test("a slide's file that lost its head line, its name or its lines is still that slide's, and only a deleted one takes the slide", async () => {
  const file = await opened();
  const name = /\{\w+\}/u.exec(text(at(file, 1)))?.[0] ?? "";
  edit(at(file, 1), /^.*\n/u, "");
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  const headless = await ao("save", file);
  expect([headless.exit, headless.text.includes(`read as slide ${name}`), text(at(file, 1)).startsWith(`# ${name} slide 1`), slides(file).length]).toEqual([0, true, true, 3]);
  edit(at(file, 1), /^# \{\w+\} /u, "# ");
  renameSync(at(file, 1), join(`${file}.ao`, "slides/01-fees.md"));
  expect([(await ao("save", file)).text.includes(`read as slide ${name}`), slides(file).length]).toEqual([true, 3]);
  writeFileSync(at(file, 2), "");
  const emptied = await ao("save", file);
  expect([emptied.text.includes("to delete the slide, delete its file"), (await again(file, 2)).length > 100]).toEqual([true, true]);
  rmSync(at(file, 2));
  expect((await ao("save", file)).exit).toBeLessThan(2);
  await again(file, 1);
  expect(slides(file)).toHaveLength(2);
});

test("close leaves a folder with edits that no save took, takes it away with --discard, and names what this work left wrong", async () => {
  const file = await opened();
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  const held = await ao("close", file);
  expect([held.exit, existsSync(`${file}.ao`), held.text.includes(slides(file)[0] ?? "-")]).toEqual([1, true, true]);
  expect([(await ao("close", file, "--discard")).exit, existsSync(`${file}.ao`), Buffer.from(harbour()).equals(bytes(file))]).toEqual([0, false, true]);
  await ao("open", file);
  writeFileSync(at(file, 3), `${text(at(file, 3)).trimEnd()}\ntext box · x 12.00 y 6.00 w 6.00 h 0.50: Past the edge of the slide\n`);
  await ao("save", file);
  const left = await ao("close", file);
  expect([left.text.split("\n").filter((l) => l.startsWith("- slide 3")).length, (await ao("close", file)).exit, existsSync(`${file}.ao`)]).toEqual([1, 0, false]);
});

test("every slide, box and line has the same anchor after a close and an open, and in a copy", async () => {
  const file = await opened();
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  await ao("save", file);
  const lines = (f: string): string[] => slides(f).flatMap((_, k) => text(at(f, k + 1)).split("\n").filter((l) => /\{\w+\}/u.test(l) && !l.includes("⚑")));
  const [names, was] = [slides(file), lines(file)];
  expect((await ao("close", file)).exit).toBe(0);
  await ao("open", file);
  const copy = copied(file, "Copy.pptx");
  await ao("open", copy);
  expect([slides(file), lines(file), lines(copy), was.length > 10]).toEqual([names, was, was, true]);
});

test("save writes nothing over a deck that another program changed since, and open lays its change into the folder", async () => {
  const file = await opened();
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  const theirs = withPart(harbour(), "/ppt/slides/slide1.xml", (xml) => xml.replace("What changes", "What will change"));
  writeFileSync(file, theirs);
  const save = await ao("save", file);
  expect([save.exit, /^Not saved/u.test(save.text), Buffer.from(theirs).equals(bytes(file)), text(at(file, 1)).includes("Fees rise by 4%")]).toEqual([1, true, true, true]);
  const open = await ao("open", file);
  expect([open.exit, open.text.includes(`Your unsaved edits in slides/${slides(file)[0] ?? ""}`), text(at(file, 1)).includes("What will change")]).toEqual([0, true, true]);
});

test("find names the slide that says the words with no folder open, and says where they are nowhere", async () => {
  const file = written("Quay.pptx", harbour());
  const [found, none] = [await ao("find", file, "Winter storage"), await ao("find", file, "shelf ladder")];
  expect([found.exit, /^- slide 1 .*Winter storage stays free/mu.test(found.text), /nowhere/u.test(none.text), existsSync(`${file}.ao`)]).toEqual([0, true, true, false]);
});

test("check ends with 1 where a deck needs a look and with 0 where none is wrong", async () => {
  const wrong = written("Wrong.pptx", deckOf([{ layout: "Title Only", pieces: [title("Fees"), textBox("Low", 9, "Past the edge")] }]));
  const right = written("Right.pptx", deckOf([{ layout: "Title Only", pieces: [title("Fees")] }]));
  const [a, b] = [await ao("check", wrong), await ao("check", right)];
  expect([a.exit, a.text.includes("slide 1"), b.exit]).toEqual([1, true, 0]);
});

test("look draws each slide under its file's name, a save draws those it changed, and without a drawing program both say so", async () => {
  const drawing = cannedSoffice([heavyPdf(3, 2)]).env;
  const file = await opened();
  const drawn = (): string[] => (existsSync(`${file}.pages`) ? readdirSync(`${file}.pages`).sort() : []);
  const png = (n: number): string => basename(at(file, n)).replace(/md$/u, "png");
  const blind = await ao("look", file);
  expect([blind.exit, blind.text.includes("no renderer found"), drawn()]).toEqual([0, true, []]);
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  const save = await runAo(["save", file], drawing);
  expect([save.exit, drawn()]).toEqual([0, [png(1)]]);
  const look = await runAo(["look", file, "--pages", "2-3"], drawing);
  expect([look.exit, drawn()]).toEqual([0, [png(1), png(2), png(3)]]);
  // How near a slide's edge its pieces are drawn is measured, not seen in a drawing.
  const near = async (...more: string[]): Promise<string[]> => (await ao("look", file, "--near", "1.4", ...more)).text.split("\n").filter((l) => /slides\/03\S* \{\w+\} text box: .*bottom/u.test(l));
  expect([(await near()).length, (await near("--pages", "1-2")).length, (await ao("look", file, "--near", "none")).exit]).toEqual([1, 0, 2]);
});

test("new makes a deck to write slides into, in another deck's look with --like, names the pictures beside it, and goes over no file that is there", async () => {
  const like = written("Quay.pptx", harbour());
  writeFileSync(join(dirname(like), "crane.png"), pngOf({ w: 900, h: 720, bands: ["1F4E79"] }));
  for (const more of [[], ["--like", like]]) {
    const file = join(dirname(like), `New${more.length}.pptx`);
    const made = await ao("new", file, ...more);
    expect([made.exit, made.text.includes("crane.png (900 × 720)")]).toEqual([0, true]);
    writeFileSync(join(`${file}.ao`, "slides/09a.md"), '# slide · layout "Title and Content"\ntitle: A first point\ncontent:\n  One thing\n');
    expect((await ao("save", file)).exit).toBe(0);
    expect(await again(file, slides(file).length)).toContain("One thing");
    const was = bytes(file);
    expect([(await ao("new", file, ...more)).exit, Buffer.from(was).equals(bytes(file))]).toEqual([2, true]);
  }
  const no = join(dirname(like), "No.pptx");
  expect([(await ao("new", no, "--like", join(dirname(like), "None.pptx"))).exit, existsSync(no)]).toEqual([2, false]);
});

const OLD = fileURLToPath(new URL("./testing/from-old/", import.meta.url));
test("new --from makes a deck of an old one and names each word that is not in both, and a locked one makes none", async () => {
  const today = bytes(join(OLD, "mooring.pptx"));
  const ppt = new Uint8Array(gunzipSync(bytes(join(OLD, "mooring.ppt.gz"))));
  const made = async (from: Uint8Array, name: string, answer: Uint8Array): Promise<Said & { readonly there: boolean }> => {
    const source = written(name, from);
    const file = join(dirname(source), "new.pptx");
    const said = await runAo(["new", file, "--from", source], cannedSoffice([answer], "pptx").env);
    return { ...said, there: existsSync(file) };
  };
  const lost = withPart(today, "/ppt/slides/slide2.xml", (xml) => xml.replace("Tovrin", ""));
  const notes = withPart(today, "/ppt/notesSlides/notesSlide1.xml", (xml) => xml.replace("spare lines", "spare rope"));
  for (const [name, from] of [["mooring.ppt", ppt], ["mooring.odp", bytes(join(OLD, "mooring.odp"))]] as const) {
    const same = await made(from, name, today);
    expect([name, same.exit, same.there, /3 slides \(1 hidden\), 28 words/u.test(same.text)]).toEqual([name, 0, true, true]);
    expect(await made(from, name, lost)).toMatchObject({ exit: 1, text: expect.stringMatching(/1 word of slide 2: "Tovrin"/u) as string });
  }
  expect(await made(ppt, "mooring.ppt", notes)).toMatchObject({ exit: 1, text: expect.stringMatching(/notes of slide 1: "lines"/u) as string });
  // The mark of an open deck in its Current User stream ([MS-PPT] 2.3.2), and the one of a scrambled deck.
  const locked = ppt.slice();
  locked.set([0xdf, 0xc4, 0xd1, 0xf3], Buffer.from(locked).indexOf(Buffer.from([0x5f, 0xc0, 0x91, 0xe3])));
  expect(await made(locked, "locked.ppt", today)).toMatchObject({ exit: 2, there: false });
});

test("pending names a deck whose folder holds edits that no save took, until one takes them", async () => {
  const file = written("Quay.pptx", harbour());
  const session = { PATH: "", CLAUDE_CODE_SESSION_ID: "pending-deck", AO_DATA: join(dirname(file), "data") };
  const pending = (): Promise<Said> => runAo(["pending", "--session", "pending-deck"], { AO_DATA: session.AO_DATA });
  await runAo(["open", file], session);
  const before = await pending();
  edit(at(file, 1), "Fees rise by 3%", "Fees rise by 4%");
  const edited = await pending();
  await runAo(["save", file], session);
  expect([before.exit, edited.exit, edited.text.includes(`${file}.ao/`), (await pending()).exit]).toEqual([0, 1, true, 0]);
});
