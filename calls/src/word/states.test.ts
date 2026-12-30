// The states of a table, each in its colour: what a key under or beside the table says counts as a row that shows it,
// and a state that stands in the colour of another is told with whose it is and what gives it its own.
import { expect, test } from "vitest";
import { folderSaved } from "../testing/folder.ts";
import { each } from "../testing/each.ts";
import { made, type Rows, type Typed } from "../testing/sheets.ts";
import { cell, file, grid, p, saved, under, written } from "../testing/word-folder.ts";

const FILLS: Readonly<Record<string, string>> = { Late: "C0392B", Due: "F6B26B", Done: "6AA84F", Parked: "8E7CC3" };
const shade = (fill = ""): string => (fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`);
const ink = (colour = ""): string => `<w:color w:val="${colour}"/>`;
type State = (state: string) => string;
const filled: State = (s) => cell(s, { tc: shade(FILLS[s]) });
const JOBS = { Drain: "Late", Gutter: "Due", Porch: "Late", Fence: "Due", Shed: "Done" };
const jobs = (as: State = filled, rows: Readonly<Record<string, string>> = JOBS): string =>
  grid("", cell("Job", { look: "<w:b/>" }) + cell("State", { look: "<w:b/>" }), ...Object.entries(rows).map(([job, state]) => cell(job) + as(state)));
const STATES = Object.keys(FILLS);
const keyOf = (as: State): string => grid("", STATES.map(as).join(""));
const KEY = keyOf((s) => cell(`${s}: see the plan`, { tc: shade(FILLS[s]) }));
const parked = written(["Gutter | [shaded F6B26B] Due", "Gutter | [shaded F6B26B] Parked"]);
const row = (lines: readonly string[], job: string): string => lines.find((l) => l.startsWith(`| ${job} |`)) ?? "";

test("a state that only a key names takes the key's colour, typed over another and in a new row, tracked too", async () => {
  const works = file(jobs(), p(""), KEY, p(""));
  for (const tracked of [false, true]) {
    const s = await saved(works, (l) => under("| Shed |", "| Roof | Parked |")(parked(l)), { tracked });
    expect([row(s.lines, "Gutter"), row(s.lines, "Roof")]).toEqual(["| Gutter | [shaded 8E7CC3] Parked |", "| Roof | [shaded 8E7CC3] Parked |"]);
    expect(s.told).toContain('"Parked" is shaded 8E7CC3, as "Parked: see the plan" is in another table');
  }
});

test("a key is read in each form that people give it, and one in other colours than the table's is not", async () => {
  const names = Object.entries({ Red: "Late", Amber: "Due", Green: "Done", Violet: "Parked" });
  const inInk: State = (s) => cell(s, { look: ink(FILLS[s]) });
  const other = ["FFD966", "9FC5E8", "D5A6BD", "B6D7A8"];
  const typed = written([/(Gutter \| .*)Due/u, "$1Parked"]);
  const dotted = (s: string): string => `<w:r><w:rPr>${ink(FILLS[s])}</w:rPr><w:t xml:space="preserve">● </w:t></w:r><w:r><w:t>${s}</w:t></w:r>`;
  const dots: State = (s) => cell(s).replace(/<w:r>.*<\/w:r>/u, dotted(s));
  await each([
    ["a table whose rows show one state alone", jobs(filled, { Drain: "Due", Gutter: "Due", Porch: "Due" }), KEY, "[shaded 8E7CC3] Parked"],
    ["words in a colour", jobs(inInk), keyOf((s) => cell(s, { look: ink(FILLS[s]), tc: shade("EDEDED") })), "[Parked]{colour 8E7CC3}"],
    ["a colour's name and what it is for", jobs(), grid("", ...names.map(([name, s]) => cell(`${name}: ${s.toLowerCase()}`, { tc: shade(FILLS[s]) }))), "[shaded 8E7CC3] Parked"],
    ["what it is for in the next cell", jobs(), grid("", ...names.map(([name, s]) => cell(name, { tc: shade(FILLS[s]) }) + cell(s))), "[shaded 8E7CC3] Parked"],
    ["a line of dots", jobs(dots), `<w:p>${STATES.map(dotted).join("")}</w:p>`, "[● ]{colour 8E7CC3}Parked"],
    ["other colours", jobs(), keyOf((s) => cell(s, { tc: shade(other[STATES.indexOf(s)]) })), "[shaded F6B26B] Parked"],
  ], async (_, table, key, state) => {
    expect(row((await saved(file(table, p(""), key, p("")), typed)).lines, "Gutter")).toBe(`| Gutter | ${state} |`);
  });
});

test("a state in the colour of another stays in it and is told with whose it is; with a colour of its own it is not", async () => {
  const works = file(p("Works this month"), jobs(), p(""));
  const typedOver = await saved(works, written(["[shaded F6B26B] Due |", "[shaded F6B26B] Lost |"]));
  expect(typedOver.told).not.toContain("stands in");
  const one = (state: string): Promise<{ readonly told: string }> => saved(works, written(["Gutter | [shaded F6B26B] Due", `Gutter | ${state}`]));
  await each([
    ["a new state", "[shaded F6B26B] Lost", '"Lost" stands in F6B26B, which is "Due" in this table: [shaded RRGGBB] on its line gives it a colour of its own'],
    ["one of another row", "[shaded 6AA84F] Late", '"Late" stands in 6AA84F, which is "Done" in this table: [shaded C0392B] on its line gives it its own'],
  ], async (_, state, told) => expect((await one(state)).told).toContain(told));
  for (const state of ["[shaded F6B26B] Due, parts late", "[shaded 3D85C6] Lost"]) expect((await one(state)).told).not.toContain("stands in");
});

test("a key on a sheet, under its list, beside it or on a sheet of its own, gives a state its colour", async () => {
  const s = (state: string, words = state): Typed => ({ v: words, s: { fill: FILLS[state] ?? "" } });
  const list: Rows = [["Job", "State"], ...Object.entries(JOBS).map(([job, state]) => [job, s(state)])];
  const type = { "sheets/Jobs.md": written(["Gutter | Due", "Gutter | Parked"]) };
  await each([
    ["under it", { Jobs: [...list, [], [], ...STATES.map((x) => [null, s(x)])] }],
    ["beside it", { Jobs: list.map((r, k) => [...r, null, null, s(STATES[k - 1] ?? "", ""), STATES[k - 1] === undefined ? null : `${STATES[k - 1]}: see the plan`]) }],
    ["on a sheet of its own", { Jobs: list, Key: STATES.map((x) => [s(x), "see the plan"]) }],
  ], async (_, sheets) => {
    const r = await folderSaved(made(sheets), type);
    expect(r.lines("format.md").find((l) => /^B3\b/u.test(l))).toBe("B3: fill 8E7CC3");
  });
});
