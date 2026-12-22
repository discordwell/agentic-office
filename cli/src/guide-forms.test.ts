// The short form of a folder's guide, asked for by --guide short or AO_GUIDE=short: the facts of the whole guide in
// their own words and none of its advice, for a Word file, a workbook, a deck and a PDF. Nothing asked for, the guide
// is whole. The folder keeps the form through a save, an undo and a second open, until another is asked for, edits no
// save took included.
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer, type AoServer } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";
import { letterPage } from "./testing/pdf-written.ts";

const servers: AoServer[] = [];
afterEach(async () => {
  for (const s of servers.splice(0)) await s.close();
  removeCopies();
});

const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path = "README.md"): string => readFileSync(at(file, path), "utf8");
/** The first file of a folder of the file's folder, such as its first slide. */
const first = (file: string, folder: string): string =>
  join(folder, readdirSync(at(file, folder)).sort()[0] ?? "");
const change = (file: string, path: string, edit: (text: string) => string): void =>
  writeFileSync(at(file, path), edit(read(file, path)));

async function ran(...args: string[]): Promise<string> {
  const out = await runAo(args, {});
  expect(out.text).not.toMatch(/^Not (?:saved|written)/mu);
  expect(out.exit).toBe(0);
  return out.text;
}

/** A new file of ao's own starter, closed. */
async function made(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ran("new", file);
  await ran("close", file);
  return file;
}
/** A page of one line and a printed box for an answer, which the guide says how to fill. */
const pdf = async (): Promise<string> =>
  written("Kiln.pdf", letterPage([
    "0 G 0.75 w 72 600 360 40 re S",
    "0 g BT /F1 10 Tf 72 700 Td (The kiln cools overnight.) Tj 0 -50 Td (Name of who lit it) Tj ET",
  ]));

interface Kind {
  readonly make: () => Promise<string>;
  /** Advice of the whole guide, and a fact beside it. */
  readonly advice: RegExp;
  readonly fact: RegExp;
  /** An edit a save writes. */
  readonly edit: (file: string) => void;
  /** The most characters the short form of this file may have. */
  readonly cap: number;
}
const KINDS: readonly (readonly [string, Kind])[] = [
  [
    "a Word file",
    {
      make: () => made("Kiln.docx"),
      advice: /Points for the user go in your reply/u,
      fact: /^A new line is like the nearest of its kind or the line \[like \{anchor\}\] names\.$/mu,
      edit: (f) => change(f, "body.md", (t) => `The kiln cools overnight.\n${t}`),
      cap: 2_900,
    },
  ],
  [
    "a workbook",
    {
      make: () => made("Kiln.xlsx"),
      advice: /Keep the book's look/u,
      fact: /^A formula column fills itself in new rows: leave its cell empty\.$/mu,
      edit: (f) => change(f, first(f, "sheets"), (t) => `${t.trimEnd()}\nA1: Kiln\n`),
      cap: 2_400,
    },
  ],
  [
    "a deck",
    {
      make: () => made("Kiln.pptx"),
      advice: /What the room must weigh to decide stays on the slides/u,
      fact: /^deck\.md's `footer:` and `slide numbers:` put them on every slide\.$/mu,
      edit: (f) => change(f, first(f, "slides"), (t) => t.replace(/( title · .*: )$/mu, "$1Kiln")),
      cap: 5_900,
    },
  ],
  [
    "a PDF",
    {
      make: pdf,
      advice: /Enter what the user's own words give, doubt in the reply/u,
      fact: /^page-order\.md is the pages in order/mu,
      edit: (f) => change(f, "notes.md", (t) => `${t}on page 1 "kiln": Which one?\n`),
      cap: 1_500,
    },
  ],
];

/** Whether `part`'s characters stand in `whole` in their order, a sentence's capital apart. */
function drawnFrom(part: string, whole: string): boolean {
  const [a, b] = [part.toLowerCase(), whole.toLowerCase()];
  let k = 0;
  for (const c of b) if (c === a[k]) k++;
  return k === a.length;
}

describe.each(KINDS)("%s", (_, kind) => {
  it("has its whole guide where nothing is asked for, and its facts alone in short", async () => {
    const file = await kind.make();
    await ran("open", file);
    const whole = read(file);
    expect(whole).toMatch(kind.advice);
    const printed = await ran("open", file, "--guide", "short");
    const short = read(file);
    expect(printed).toContain(short.trimEnd());
    expect(short).not.toMatch(kind.advice);
    expect(short).toMatch(kind.fact);
    const lines = whole.split("\n");
    for (const l of short.split("\n"))
      expect({ l, of: lines.some((w) => drawnFrom(l, w)) }).toEqual({ l, of: true });
    expect(short).not.toMatch(/\n\n\n|[ ;,]$/mu);
    expect(short.length).toBeLessThanOrEqual(kind.cap);
  });

  it("keeps the form through a save, an undo and a second open until another is asked for", async () => {
    const file = await kind.make();
    await ran("open", file, "--guide", "short");
    kind.edit(file);
    await ran("save", file);
    expect(read(file)).not.toMatch(kind.advice);
    await ran("undo", file);
    expect(read(file)).not.toMatch(kind.advice);
    await ran("open", file);
    expect(read(file)).not.toMatch(kind.advice);
    await ran("open", file, "--fresh");
    expect(read(file)).not.toMatch(kind.advice);
    await ran("open", file, "--guide", "full");
    expect(read(file)).toMatch(kind.advice);
  });

  it("takes another form while its folder holds an edit, which the next save writes", async () => {
    const file = await kind.make();
    await ran("open", file);
    kind.edit(file);
    expect(await ran("open", file, "--guide", "short")).toContain("holds edits no save took");
    expect(read(file)).not.toMatch(kind.advice);
    expect(await ran("save", file)).toMatch(/^Saved /u);
  });
});

it("the heads of charts.md and of a PDF's notes.md hold their facts alone in short", async () => {
  const book = await made("Glaze.xlsx");
  const file = await pdf();
  for (const f of [book, file]) await ran("open", f);
  expect(read(file, "notes.md")).toContain("A note asking for a change stands alone");
  for (const f of [book, file]) await ran("open", f, "--guide", "short");
  expect(read(book, "charts.md")).toContain("# (kinds: column, bar, line, pie, area");
  const notes = read(file, "notes.md");
  expect(notes).not.toMatch(/stands alone|Print all of a review's notes/u);
  expect(notes).toContain("# `printed ` before a note prints it");
});

it("AO_GUIDE asks for a form where --guide does not, on the command line and in ao mcp, and close forgets it", async () => {
  const advice = KINDS[0]?.[1].advice ?? /./u;
  const file = await made("Kiln.docx");
  expect((await runAo(["open", file, "--guide", "full"], { AO_GUIDE: "short" })).exit).toBe(0);
  expect(read(file)).toMatch(advice);
  expect((await runAo(["open", file], { AO_GUIDE: "short" })).exit).toBe(0);
  expect(read(file)).not.toMatch(advice);
  await ran("close", file);
  await ran("open", file);
  expect(read(file)).toMatch(advice);
  const s = aoServer({ AO_GUIDE: "short" });
  servers.push(s);
  const answer = await s.service.call("open", { path: file });
  expect(answer.isError).not.toBe(true);
  expect(answer.text).not.toMatch(advice);
  const other = written("Glaze.docx", new Uint8Array());
  rmSync(other);
  expect((await s.service.call("new", { path: other })).text).not.toMatch(advice);
  expect(read(other)).not.toMatch(advice);
});
