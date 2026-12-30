// What a close does beyond the round of command.always.test.ts: the file as it was given is left beside it where that is
// asked, the drawings of a look go too, a folder named in place of its file is that file, files still open are named,
// and folders that ao may not read hold no close back.
import { chmodSync, existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, test, vi } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, bytesAt, folderOf, KINDS, LET, onEachKind, put, typed } from "./testing/kinds.ts";

const shut: string[] = [];
afterEach(() => {
  vi.useRealTimers();
  for (const dir of shut.splice(0)) if (existsSync(dir)) chmodSync(dir, 0o755);
  removeCopies();
});

const beside = (path: string, name: string): string => join(dirname(path), name);
const names = (path: string): string[] => readdirSync(dirname(path)).sort();
/** Said once where the folder no longer has the file as it was given. */
const GONE = "as you got it";
/** A file opened, typed in and saved, with these flags; what the save says. */
async function worked(path: string, was: string, now: string, ...flags: string[]): Promise<string> {
  await ao("open", path);
  typed(path, was, now);
  const save = await ao("save", path, ...flags);
  expect(save.exit, save.text).toBe(0);
  return save.text;
}

test("a file as it was given is said to be gone by the first close, once, and is left where a close or a save is asked for it", () => onEachKind(async (kind) => {
  const { name, bytes } = KINDS[kind];
  const ext = name.slice(name.lastIndexOf("."));
  const path = put(kind);
  expect(await worked(path, LET, "Dunmarrow Sailing 12")).not.toContain(GONE);
  const first = await ao("close", path);
  expect(first.text.split("\n").filter((l) => l.includes(GONE))).toEqual([expect.stringContaining(`ao close "${name}" --original "Slips (original)"`)]);
  const second = await worked(path, "Dunmarrow Sailing 12", "Dunmarrow Rowing 12", "--close", "--original", "Slips as sent");
  expect([second.includes(GONE), names(path)]).toEqual([false, [name, `Slips as sent${ext}`].sort()]);
  const now = bytesAt(path);
  expect((await ao("close", path, "--original", `Slips (original)${ext}`)).exit).toBe(0);
  expect([`Slips as sent${ext}`, `Slips (original)${ext}`].map((n) => bytesAt(beside(path, n)))).toEqual([bytes, bytes]);
  expect(bytesAt(path)).toEqual(now);
}));

test("the file as it was given goes over no file that stands and into no other folder, and then nothing is saved or closed", async () => {
  const path = put("a Word file");
  writeFileSync(beside(path, "Slips old.docx"), "theirs");
  mkdirSync(beside(path, "kept"));
  await ao("open", path);
  typed(path, LET, "Dunmarrow Sailing 12");
  for (const name of ["Slips old.docx", "Slips.docx", "kept/Slips.docx"]) {
    expect(await ao("save", path, "--close", "--original", beside(path, name))).toEqual({ exit: 1, text: expect.stringContaining("Not saved: ") });
    expect([bytesAt(path), existsSync(folderOf(path))]).toEqual([KINDS["a Word file"].bytes, true]);
  }
  await ao("save", path);
  expect(await ao("close", path, "--original", "Slips old.docx")).toEqual({ exit: 1, text: expect.stringContaining('"Slips old.docx" is in the folder already') });
  expect([readFileSync(beside(path, "Slips old.docx"), "utf8"), existsSync(folderOf(path))]).toEqual(["theirs", true]);
});

test("the file as it was given is each session's own, is kept for a day, and is none where nothing was saved or ao new made the file", async () => {
  const path = put("a Word file");
  const as = (id: string, ...args: string[]): ReturnType<typeof runAo> => runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: id });
  await as("one", "open", path);
  expect((await as("one", "close", path, "--original", "Slips as sent")).text).toContain("No original left: Slips.docx is as it was given.");
  await as("one", "open", path);
  typed(path, LET, "Dunmarrow Sailing 12");
  await as("one", "save", path);
  const between = bytesAt(path);
  await as("two", "open", path);
  typed(path, "Dunmarrow Sailing 12", "Dunmarrow Rowing 12");
  await as("two", "save", path, "--close");
  await as("two", "close", path, "--original", "Slips before");
  expect(bytesAt(beside(path, "Slips before.docx"))).toEqual(between);
  const made = beside(path, "Rates.docx");
  await as("one", "new", made);
  writeFileSync(join(folderOf(made), "body.md"), "The rates stand.\n");
  expect((await as("one", "save", made, "--close")).text).not.toContain(GONE);
  expect((await as("one", "close", made, "--original", "Rates as sent")).text).toContain("No original left: Rates.docx was made in this work.");
  vi.useFakeTimers({ toFake: ["Date"], now: Date.now() + 25 * 60 * 60_000 });
  expect((await as("two", "close", path, "--original", "Slips late")).text).toContain("No original left: ao holds no earlier Slips.docx.");
});

test("a close removes the drawings a look left, and says that there is nothing to close where nothing is", async () => {
  for (const { name } of Object.values(KINDS)) {
    const path = written(name, new Uint8Array());
    mkdirSync(`${path}.pages`);
    writeFileSync(join(`${path}.pages`, "page-01.png"), "");
    expect([await ao("close", path), await ao("close", path), existsSync(`${path}.pages`)]).toEqual([
      { exit: 0, text: `Closed: ${path}.pages/ is removed.` },
      { exit: 0, text: `Nothing to close: ${name} has no folder.` },
      false,
    ]);
  }
});

test("a file's folder given in the file's place is that file, and a close names the files of the same folder that are still open", async () => {
  const path = put("a workbook");
  const [talk, plan] = [beside(path, "Slips talk.pptx"), beside(path, "Slips plan.pdf")];
  await ao("open", path);
  await ao("new", talk);
  writeFileSync(plan, KINDS["a PDF"].bytes);
  mkdirSync(`${plan}.pages`);
  writeFileSync(join(`${plan}.pages`, "page-1.png"), "");
  typed(path, LET, "Dunmarrow Sailing 12");
  expect(await ao("close", `${folderOf(path)}/`)).toEqual({ exit: 1, text: expect.stringMatching(/^Not closed: .* holds edits no save took/u) });
  const save = await ao("save", folderOf(path), "--close");
  expect(save.text).toContain('Still open in this folder: "Slips plan.pdf" (its drawn pages), "Slips talk.pptx": ao close each');
  expect([existsSync(folderOf(path)), existsSync(folderOf(talk)), existsSync(`${plan}.pages`)]).toEqual([false, true, true]);
  // With --discard the edits go too, and the file stays as it is.
  writeFileSync(join(folderOf(talk), "deck.md"), "");
  const was = bytesAt(talk);
  expect((await ao("close", folderOf(talk), "--discard")).exit).toBe(0);
  expect([existsSync(folderOf(talk)), bytesAt(talk)]).toEqual([false, was]);
  expect((await ao("close", plan)).text).not.toContain("Still open");
});

/** A folder with a file in it that nobody may read, list or write in, until the test ends. */
function unreadable(dir: string): void {
  mkdirSync(dir, { recursive: true });
  writeFileSync(join(dir, "kept.txt"), "");
  chmodSync(dir, 0);
  shut.push(dir);
}
// A user who may read every folder has none that cannot be read.
const asRoot = process.getuid?.() === 0;

test.skipIf(asRoot)("folders beside the file that ao may not read hold no close back, and one of its own is named with how to remove it", async () => {
  const path = put("a Word file");
  for (const dir of ["Other.docx.ao", "More.docx.pages", "work/sub"]) unreadable(beside(path, dir));
  await ao("open", path);
  expect(await ao("close", path)).toEqual({ exit: 0, text: expect.stringMatching(/^Closed: /u) });
  await ao("open", path);
  unreadable(`${path}.pages`);
  expect(await ao("close", path)).toEqual({
    exit: 1,
    text: `Not closed: ${path}.pages/ cannot be removed; ${path}.ao/ is. Run chmod -R u+rwX "${path}.pages", then ao close "${basename(path)}" again.`,
  });
  chmodSync(`${path}.pages`, 0o755);
  expect([(await ao("close", path)).exit, existsSync(`${path}.pages`)]).toEqual([0, false]);
});

test.skipIf(asRoot)("a file whose folder may not be read or written is named by each command in one line, with what to run", () => onEachKind(async (kind) => {
  const path = put(kind);
  await ao("open", path);
  chmodSync(folderOf(path), 0);
  shut.push(folderOf(path));
  for (const verb of ["open", "save", "undo", "close"])
    expect(await ao(verb, path)).toEqual({ exit: 2, text: `ao: you may not read or write ${path}.ao/. Run chmod -R u+rwX "${path}.ao", then ao ${verb} "${basename(path)}" again.` });
  chmodSync(folderOf(path), 0o755);
  expect((await ao("close", path)).exit).toBe(0);
  chmodSync(dirname(path), 0o555);
  shut.push(dirname(path));
  expect(await ao("open", path)).toEqual({ exit: 2, text: expect.stringContaining(`you may not write in ${dirname(path)}/`) });
}));
