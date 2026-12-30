// The folder that an open names for scripts and scratch files: one for each file, outside the folder of the person's
// files. A close takes it away with what it knows as scratch, and leaves, moves out or names all else, so that nothing
// a person might want goes with it.
import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, statSync, symlinkSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test, vi } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { ao, folderOf, KINDS, LET, onEachKind, put, typed } from "./testing/kinds.ts";
import { removeScratch, scratchNamed } from "./testing/scratch.ts";
import { drawing } from "./testing/toc.ts";

afterEach(() => {
  vi.unstubAllEnvs();
  removeScratch();
  removeCopies();
});

/** The file opened: the folder its open names for scratch files. */
const placeOf = async (path: string): Promise<string> => scratchNamed((await ao("open", path)).text);
const lay = (dir: string, files: Readonly<Record<string, string>>): void => {
  for (const [name, text] of Object.entries(files)) {
    mkdirSync(dirname(join(dir, name)), { recursive: true });
    writeFileSync(join(dir, name), text);
  }
};
const closed = async (path: string, ...flags: string[]): Promise<string> => {
  const { exit, text } = await ao("close", path, ...flags);
  expect(exit, text).toBe(0);
  return text;
};

test("the folder is empty, this user's alone, outside the file's folder, the same at each open and another for each file", async () => {
  const [path, other] = [put("a Word file"), put("a deck")];
  const place = await placeOf(path);
  expect([place.startsWith(dirname(path)), readdirSync(place), statSync(place).mode & 0o077]).toEqual([false, [], 0]);
  expect(await placeOf(other)).not.toBe(place);
  await closed(path);
  expect(await placeOf(path)).toBe(place);
  await closed(path);
  // A link that stands there since leads to somebody's files.
  symlinkSync(dirname(path), place);
  const next = await placeOf(path);
  expect([next === place, readdirSync(next)]).toEqual([false, []]);
  // Where the folder for such folders takes none, it is work/ beside the file.
  writeFileSync(join(dirname(path), "temp"), "");
  vi.stubEnv("TMPDIR", join(dirname(path), "temp"));
  await closed(path);
  expect((await ao("open", path)).text).toContain(`${join(dirname(path), "work")}/`);
});

test("a close takes away scripts, what they leave, drawings and copies of the file, and leaves and names once what it does not know", async () => {
  const path = put("a Word file");
  const place = await placeOf(path);
  copyFileSync(path, join(place, "before.docx"));
  lay(place, { "fix.py": "print(1)\n", "run/check": "#!/bin/sh\n", "run/__pycache__/fix.cpython-312.pyc": "x", "x/[Content_Types].xml": "<Types/>", "x/word/document.xml": "<w:document/>" });
  expect((await runAo(["look", path, "--out", join(place, "pages")], drawing([["Slips"]]))).exit).toBe(0);
  expect(await closed(path)).not.toContain(place);
  expect(existsSync(place)).toBe(false);
  await placeOf(path);
  lay(place, { "fix.py": "print(1)\n", "rates.csv": "shade,3\n", "x/[Content_Types].xml": "<Types/>", "x/notes.txt": "Ask about the shade.\n" });
  expect((await closed(path)).split("\n").filter((l) => l.includes(place))).toEqual([expect.stringMatching(/^Left: (?!.*fix\.py).*rates\.csv and x\//u)]);
  expect([readFileSync(join(place, "rates.csv"), "utf8"), existsSync(join(place, "x/notes.txt")), existsSync(join(place, "fix.py"))]).toEqual(["shade,3\n", true, false]);
  await placeOf(path);
  expect(await closed(path)).not.toContain(place);
});

test("the state of a folder written by another program names no folder to be taken away", async () => {
  const path = put("a Word file");
  await placeOf(path);
  const mine = join(dirname(path), "mine");
  lay(mine, { "plan.py": "print(3)\n" });
  writeFileSync(join(folderOf(path), ".state/scratch.json"), JSON.stringify({ place: mine, there: [], beside: false }));
  expect((await ao("close", path)).exit).not.toBe(0);
  expect(existsSync(join(mine, "plan.py"))).toBe(true);
});

test("of work/ inside its folder a save keeps all and says where it belongs, and a close moves out what is no script", () => onEachKind(async (kind) => {
  const path = put(kind);
  for (const how of [["close"], ["close", "--discard"], ["save", "--close"]] as const) {
    const place = await placeOf(path);
    lay(join(folderOf(path), "work"), { "check.py": "print()\n", "rates.csv": "shade,3\n" });
    if (how[1] === "--close") {
      typed(path, LET, "Dunmarrow Sailing 12");
      const save = await ao("save", path);
      expect([save.exit, save.text.includes(`${place}/`), existsSync(join(folderOf(path), "work/check.py"))]).toEqual([0, true, true]);
    }
    expect(await ao(how[0], path, ...how.slice(1))).toMatchObject({ exit: 0, text: expect.stringContaining(`rates.csv in ${place}/`) });
    expect([existsSync(folderOf(path)), readdirSync(place), readFileSync(join(place, "rates.csv"), "utf8"), readdirSync(dirname(path))]).toEqual([false, ["rates.csv"], "shade,3\n", [KINDS[kind].name]]);
    removeScratch();
  }
}));

test("a close that would put such a file over another stops and removes nothing", async () => {
  const path = put("a Word file");
  const place = await placeOf(path);
  lay(place, { "rates.csv": "older\n" });
  lay(join(folderOf(path), "work"), { "check.py": "print()\n", "rates.csv": "shade,3\n" });
  expect(await ao("close", path)).toEqual({ exit: 1, text: expect.stringContaining(join(place, "rates.csv")) });
  expect([readFileSync(join(place, "rates.csv"), "utf8"), ...["check.py", "rates.csv"].map((f) => existsSync(join(folderOf(path), "work", f)))]).toEqual(["older\n", true, true]);
});

test("work/ beside the file goes with the last close where it is empty or holds only pages that a look drew, and else is left and named", async () => {
  const path = put("a Word file");
  const [work, other] = [join(dirname(path), "work"), join(dirname(path), "Rates.docx")];
  await ao("open", path);
  await ao("new", other);
  mkdirSync(join(work, "out"), { recursive: true });
  await closed(path);
  expect(existsSync(work)).toBe(true);
  await closed(other);
  expect(existsSync(work)).toBe(false);
  await ao("open", path);
  await runAo(["look", path, "--out", join(work, "after")], drawing([["Slips"], ["Rates"]]));
  expect(await closed(path)).toContain(`Removed ${work}/ too: it held only 2 page images that ao look drew.`);
  await ao("open", path);
  await runAo(["look", path, "--out", work], drawing([["Slips"]]));
  lay(work, { "page-01.png": "mine\n", "out/fix.py": "print()\n" });
  const text = await closed(path);
  expect(text).toContain(`Left: ${work}/ holds 2 files.`);
  expect(text).toContain(`rm -r "${work}"`);
  expect(readFileSync(join(work, "page-01.png"), "utf8")).toBe("mine\n");
  // One that stood there before the open is nobody's to speak of.
  await ao("open", path);
  expect(await closed(path)).not.toContain(work);
});
