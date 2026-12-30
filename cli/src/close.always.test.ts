// What a close says of others: a part that somebody else took out of the file while its folder was open is theirs, so
// nobody is told that this work lost it, or to put it back; and ao's own records are never named as left by the work.
import { existsSync, mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, test, vi } from "vitest";
import { aoData } from "../build/assets.ts";
import { bullets, deck, shape, title } from "../../calls/src/testing/decks.ts";
import { each } from "../../calls/src/testing/each.ts";
import { pdf } from "../../calls/src/testing/pdf.ts";
import { made } from "../../calls/src/testing/sheets.ts";
import { cell, file, grid, p } from "../../calls/src/testing/word-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { ao, LET, put, typed } from "./testing/kinds.ts";
import { removeScratch, scratchNamed } from "./testing/scratch.ts";

const SESSION = "close-test";
afterEach(() => {
  vi.unstubAllEnvs();
  removeScratch();
  removeCopies();
});

const slip = title("Slips") + bullets(LET);
const LETTER = [[LET, 72, 700], ["Slips are let by the month.", 72, 660]] as const;
/** Each kind of file with a part more than the one that somebody else saves in its place. */
const WITH_AND_WITHOUT: readonly (readonly [kind: string, name: string, whole: Uint8Array, without: Uint8Array])[] = [
  ["a Word file without a table", "Slips.docx", file(p(LET), grid("", cell("East") + cell("310")), p("The crane is booked.")), file(p(LET), p("The crane is booked."))],
  ["a workbook without a sheet", "Slips.xlsx", made({ Slips: [["A1", LET]], Rates: [["East", 310]] }), made({ Slips: [["A1", LET]] })],
  ["a deck without a slide", "Slips.pptx", deck([{ id: 256, shapes: slip }, { id: 257, shapes: title("East 310") }]), deck([{ id: 256, shapes: slip }])],
  ["a PDF without a page", "Slips.pdf", pdf([LETTER, [["East 310", 72, 700]]]), pdf([LETTER])],
];

/** What a save, the turn's end and a close say of one edit in `first`, which somebody saves as `theirs` once it is open. */
async function told(name: string, first: Uint8Array, theirs: Uint8Array): Promise<{ exits: number[]; close: string }> {
  const path = written(name, first);
  await ao("open", path);
  writeFileSync(path, theirs);
  await ao("open", path);
  typed(path, LET, "Dunmarrow Sailing 12");
  const save = await ao("save", path);
  const pending = await ao("pending", "--session", SESSION);
  const close = await ao("close", path);
  return { exits: [save.exit, pending.exit, close.exit], close: close.text.replaceAll(dirname(path), "") };
}

test("a file that somebody else saved without a part of it meanwhile is closed at once, as if it had come so", () => each(WITH_AND_WITHOUT, async (_, name, whole, without) => {
  vi.stubEnv("CLAUDE_CODE_SESSION_ID", SESSION);
  const [others, alone] = [await told(name, whole, without), await told(name, without, without)];
  expect(others).toEqual({ exits: [0, 0, 0], close: expect.stringMatching(/^Closed: /u) });
  expect(others.close).toBe(alone.close);
}));

test("a fault that this work left is not asked for once somebody else took out what it stood in", async () => {
  const box = (words: string): string => shape({ id: 9, name: "Note", at: [1, 6, 3, 0.4], words: [words] });
  const path = written("Slips.pptx", deck([{ id: 256, shapes: slip + box("Short note") }]));
  const long = async (): Promise<void> => {
    await ao("open", path);
    typed(path, "Short note", "The ferry carried fewer lorries than the winter before, and the quay stood empty on most Mondays");
    await ao("save", path);
  };
  await long();
  writeFileSync(path, deck([{ id: 256, shapes: slip }]));
  expect(await ao("close", path)).toEqual({ exit: 0, text: expect.stringMatching(/^Closed: (?![\s\S]*(ferry|fault))/u) });
  // Where nobody did, the first close says it.
  writeFileSync(path, deck([{ id: 256, shapes: slip + box("Short note") }]));
  await long();
  const held = await ao("close", path);
  expect([held.exit, existsSync(`${path}.ao`), held.text]).toEqual([1, true, expect.stringMatching(/^Not closed yet: [\s\S]*The ferry carried/u)]);
  expect((await ao("close", path)).exit).toBe(0);
});

/** ao's folder as a command with these variables chooses it, with the records of a session in it. */
function records(vars: Readonly<Record<string, string>>): string {
  const dir = aoData(vars);
  mkdirSync(join(dir, "sessions"), { recursive: true });
  for (const f of ["sessions/slips.txt", "last-answer.json"]) writeFileSync(join(dir, f), "{}\n");
  return dir;
}

/** Each variable that can put ao's folder in `at`. */
const WAYS: readonly (readonly [string, (at: string) => Readonly<Record<string, string>>])[] = [
  ["AO_DATA", (at) => ({ AO_DATA: join(at, "notes/kept/ao") })],
  ["CLAUDE_PLUGIN_DATA", (at) => ({ CLAUDE_PLUGIN_DATA: join(at, "data") })],
  ["XDG_CACHE_HOME", (at) => ({ XDG_CACHE_HOME: at })],
  ["HOME", (at) => ({ HOME: at })],
  ["TMPDIR", (at) => ({ TMPDIR: at })],
];

test("a close names what the work left beside the file, and never ao's own records, wherever a variable puts them", () => each(WAYS, async (_, vars) => {
  for (const [mine, left] of [[true, false], [false, true]] as const) {
    const path = put("a Word file");
    const place = scratchNamed((await ao("open", path)).text);
    const work = join(dirname(path), "work");
    const dirs = [records(vars(work)), records(vars(place))];
    if (left) writeFileSync(join(work, "fix.py"), "print()\n");
    writeFileSync(join(place, "fix.py"), "print()\n");
    if (mine) for (const [key, at] of Object.entries(vars(work))) vi.stubEnv(key, at);
    const { exit, text } = await ao("close", path);
    vi.unstubAllEnvs();
    expect([exit, existsSync(join(place, "fix.py")), text.includes(place)]).toEqual([0, false, false]);
    expect(dirs.map((d) => existsSync(join(d, "sessions/slips.txt")) && existsSync(join(d, "last-answer.json")))).toEqual([true, true]);
    expect([...text.matchAll(/"([^"]*\/work\/[^"]*)"/gu)].map((m) => m[1])).toEqual(left ? [join(work, "fix.py")] : []);
  }
}));
