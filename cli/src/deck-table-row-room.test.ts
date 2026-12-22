// A row added to a table with a note under it: the table's rows give the height, so that the note keeps its place and
// its gap; rows that are as low as their text move the note down by what is left, the gap as it was; and where the
// slide has no room for that the row's change says by how much. A note beside the table, or one the save places
// itself, stays as it is, and a deleted row moves nothing.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

interface Box {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}
const line = (b: Box): string => `x ${b.x.toFixed(2)} y ${b.y.toFixed(2)} w ${b.w.toFixed(2)} h ${b.h.toFixed(2)}`;
const TABLE: Box = { x: 0.9, y: 1.8, w: 8, h: 2.4 };
const NOTE: Box = { x: 0.9, y: 4.4, w: 8, h: 0.5 };

/** A deck whose slide 2 holds a table of four rows and a note, with `more` lines, saved. */
async function tally(table: Box, note: Box, more: readonly string[] = []): Promise<string> {
  const file = written("Newts.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const lines = [
    '# slide · layout "Title Only"',
    "title: Newt tally",
    ...more,
    `table · ${line(table)}`,
    "  | Pond | Ditch | Moat |",
    "  | Ospery | 4 | 2 |",
    "  | Tarnwick | 7 | 1 |",
    "  | Wexcombe | 3 | 5 |",
    `text box · ${line(note)}: Counted at dusk`,
  ];
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** The box of slide 2's line that `find` matches. */
function boxOf(file: string, find: RegExp): Box {
  const l = readFileSync(slidePath(file, 2), "utf8").split("\n").find((x) => find.test(x)) ?? "";
  const [x = 0, y = 0, w = 0, h = 0] = / · x ([\d.]+) y ([\d.]+) w ([\d.]+) h ([\d.]+)/u.exec(l)?.slice(1).map(Number) ?? [];
  return { x, y, w, h };
}
const table = (file: string): Box => boxOf(file, /\} table /u);
const note = (file: string): Box => boxOf(file, /Counted at dusk/u);
const gap = (file: string): number => Math.round((note(file).y - table(file).y - table(file).h) * 100) / 100;

const edit = (file: string, f: (text: string) => string): void => {
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  expect(f(text)).not.toBe(text);
  writeFileSync(path, f(text));
};
const addRow = (text: string): string => text.replace(/^( {2}\| \{\w+\} Tarnwick \|.*\n)/mu, "$1  | Spawn | 1 | 0 |\n");

async function saved(file: string): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

describe("a row added to a table with a note under it", () => {
  it("takes its height from the other rows, and nothing under the table moves", async () => {
    const file = await tally(TABLE, NOTE);
    edit(file, addRow);
    const text = await saved(file);
    expect(table(file)).toEqual(TABLE);
    expect(note(file)).toEqual(NOTE);
    expect(text).toMatch(/row added: "Spawn \| 1 \| 0"[^\n]*, its rows all lower to make room for it$/mu);
  });

  it("moves the note down by what rows as low as their text cannot give, its gap as it was", async () => {
    const file = await tally({ ...TABLE, h: 1.5 }, { ...NOTE, y: 3.5 });
    const [was, stood, at] = [gap(file), table(file), note(file)];
    edit(file, addRow);
    const text = await saved(file);
    expect(table(file).h).toBeGreaterThan(stood.h + 0.1);
    expect(note(file).y).toBeGreaterThan(at.y + 0.1);
    expect(gap(file)).toBeCloseTo(was, 1);
    expect(text).toMatch(/row added: [^\n]*, and what stands under the table 0\.\d\d in further down$/mu);
  });

  it("says what is missing where the note has no room to go down", async () => {
    const file = await tally({ ...TABLE, y: 4.5, h: 1.5 }, { ...NOTE, y: 6.2 });
    const at = note(file);
    edit(file, addRow);
    const text = await saved(file);
    expect(note(file)).toEqual(at);
    expect(text).toMatch(/row added: [^\n]*⚑ its rows' text still needs 0\.\d\d in more than the table had, and what stands under it can go down 0\.\d\d in: fewer rows/u);
  });

  it("leaves the height to the table where the note's own line makes room for it", async () => {
    const file = await tally(TABLE, NOTE);
    edit(file, (t) => addRow(t).replace(/^(\{\w+\} text box · x [\d.]+ y )4\.40/mu, "$15.10"));
    await saved(file);
    expect(note(file).y).toBe(5.1);
    expect(table(file).h).toBeGreaterThan(TABLE.h + 0.1);
    expect(gap(file)).toBeGreaterThanOrEqual(0.19);
  });

  it("keeps the table inside the panel drawn behind it", async () => {
    const file = await tally(TABLE, { ...NOTE, y: 5.4 }, ["rectangle · x 0.70 y 1.60 w 8.40 h 2.80"]);
    edit(file, addRow);
    await saved(file);
    expect(table(file)).toEqual(TABLE);
  });

  it("does not count a note beside the table", async () => {
    const file = await tally(TABLE, { x: 9.4, y: 4.4, w: 3, h: 0.5 });
    const at = note(file);
    edit(file, addRow);
    await saved(file);
    expect(table(file).h).toBeGreaterThan(TABLE.h + 0.1);
    expect(note(file)).toEqual(at);
  });
});

it("moves nothing where a row is deleted", async () => {
  const file = await tally(TABLE, NOTE);
  edit(file, (t) => t.replace(/^ {2}\| \{\w+\} Tarnwick \|.*\n/mu, ""));
  await saved(file);
  expect(note(file)).toEqual(NOTE);
  expect(table(file).y).toBe(TABLE.y);
});
