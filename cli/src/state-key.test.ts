// A key beside or under a table, "Late: act today" in the colour of the table's Late, counts as a row that shows which
// colour is whose: a state only the key names takes its colour, and a table whose rows show too few states is read by
// it. A symbol that goes with a state in a colour of its own does so in a new row too. Word tables and sheets.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { wordFile } from "./testing/word.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const FILLS: Readonly<Record<string, string>> = { Late: "C0392B", Due: "F6B26B", Done: "6AA84F", Parked: "8E7CC3" };
const run = (text: string, color = ""): string =>
  `<w:r>${color === "" ? "" : `<w:rPr><w:color w:val="${color}"/></w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (runs: string, fill = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr><w:p>${runs}</w:p></w:tc>`;
const table = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(rows[0]?.length ?? 0)}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl>`;
const head = (words: readonly string[]): string[] =>
  words.map((t) => cell(`<w:r><w:rPr><w:b/></w:rPr><w:t>${t}</w:t></w:r>`));
const JOBS = [["Drain", "Late"], ["Gutter", "Due"], ["Porch", "Late"], ["Fence", "Due"], ["Shed", "Done"]] as const;
const jobs = (rows: readonly (readonly [string, string])[] = JOBS): string =>
  table([head(["Job", "State"]), ...rows.map(([job, state]) => [cell(run(job)), cell(run(state), FILLS[state])])]);
const KEY = table([Object.entries(FILLS).map(([state, fill]) => cell(run(`${state}: see the plan`), fill))]);
const gap = "<w:p/>";

/** The body through `edit`, saved with `flags`: each job's state cell, and what the save says. */
async function savedWith(file: string, edit: (text: string) => string, flags: readonly string[] = []): Promise<{ states: Record<string, string>; said: string }> {
  await runAo(["open", file], {});
  editBody(file, (lines) => edit(lines.join("\n")).split("\n"));
  const said = (await runAo(["save", file, ...flags], {})).text;
  const rows = (await reopenedLines(file)).flatMap((l) => /^\{\w+\} \| (\w+) \| (.*) \|$/u.exec(l) ?? []);
  const states: Record<string, string> = {};
  for (let k = 0; k < rows.length; k += 3) states[rows[k + 1] ?? ""] = rows[k + 2] ?? "";
  return { states, said };
}
const under = (job: string, row: string) => (t: string) => t.replace(new RegExp(`(\\n[^\\n]*\\| ${job} \\|[^\\n]*)`, "u"), `$1\n${row}`);

describe.each(SAVES)("a Word table with a key under it, $how", ({ flags }) => {
  it("gives a state only the key names the key's colour, typed over another and in a new row", async () => {
    const file = wordFile("Works.docx", jobs() + gap + KEY + gap);
    const edit = (t: string): string =>
      under("Shed", "| Roof | Parked |")(t).replace("Gutter | [shaded F6B26B] Due", "Gutter | [shaded F6B26B] Parked");
    const { states, said } = await savedWith(file, edit, flags);
    expect([states["Gutter"], states["Roof"]]).toEqual(["[shaded 8E7CC3] Parked", "[shaded 8E7CC3] Parked"]);
    expect(said).toContain('"Parked" is shaded 8E7CC3, as "Parked: see the plan" is in another table');
  });
});

describe("a Word table with a key", () => {
  it("whose rows show one state alone is read by the key", async () => {
    const file = wordFile("Works.docx", jobs([["Drain", "Due"], ["Gutter", "Due"], ["Porch", "Due"]]) + gap + KEY + gap);
    const { states } = await savedWith(file, (t) => t.replace("Gutter | [shaded F6B26B] Due", "Gutter | [shaded F6B26B] Done"));
    expect(states).toMatchObject({ Drain: "[shaded F6B26B] Due", Gutter: "[shaded 6AA84F] Done" });
  });

  it("in other colours than the table's own is not read", async () => {
    const other = table([Object.keys(FILLS).map((state, k) => cell(run(state), ["FFD966", "9FC5E8", "D5A6BD", "B6D7A8"][k]))]);
    const file = wordFile("Works.docx", jobs() + gap + other + gap);
    const { states, said } = await savedWith(file, (t) => t.replace("Gutter | [shaded F6B26B] Due", "Gutter | [shaded F6B26B] Parked"));
    expect(states["Gutter"]).toBe("[shaded F6B26B] Parked");
    expect(said).toContain('"Parked" stands in F6B26B, which is "Due" in this table');
  });
});

describe("a Word table whose states are words in a colour", () => {
  it.each([
    ["words in them", (state: string) => cell(run(state, FILLS[state]), "EDEDED")],
    ["white words in fills", (state: string) => cell(run(`${state}: see the plan`, "FFFFFF"), FILLS[state])],
  ])("gives a state only a key names the key's colour, a key of %s", async (what, keyed) => {
    const inWords = what === "words in them";
    const rows = JOBS.map(([job, state]) => [cell(run(job)), inWords ? cell(run(state, FILLS[state])) : cell(run(state, "FFFFFF"), FILLS[state])]);
    const file = wordFile("Works.docx", table([head(["Job", "State"]), ...rows]) + gap + table([Object.keys(FILLS).map(keyed)]) + gap);
    const { states } = await savedWith(file, (t) => t.replace(/(Gutter \| .*)Due/u, "$1Parked"));
    expect(states["Gutter"]).toBe(inWords ? "[Parked]{colour 8E7CC3}" : "[shaded 8E7CC3] [Parked]{colour FFFFFF}");
  });
});

/** Two keys that name colours and say what each is for: in one cell, and in a cell beside it. */
const NAMES = Object.entries({ Red: "Late", Amber: "Due", Green: "Done", Violet: "Parked" });
const MEANT = {
  "says after each colour": NAMES.map(([name, state]) => [cell(run(`${name}: ${state.toLowerCase()}`), FILLS[state])]),
  "has in the cell beside each colour": NAMES.map(([name, state]) => [cell(run(name), FILLS[state]), cell(run(state))]),
};
describe("a Word table with a key of named colours", () => {
  it.each(Object.entries(MEANT))("gives a state that the key %s its colour", async (_, rows) => {
    const file = wordFile("Works.docx", jobs() + gap + table(rows) + gap);
    const { states } = await savedWith(file, (t) => t.replace("Gutter | [shaded F6B26B] Due", "Gutter | [shaded F6B26B] Parked"));
    expect(states["Gutter"]).toBe("[shaded 8E7CC3] Parked");
  });
});

describe("a Word table whose states have a coloured dot", () => {
  const dotted = (state: string): string => run("● ", FILLS[state]) + run(state);
  const file = (after: string): string =>
    wordFile("Works.docx", table([head(["Job", "State"]), ...JOBS.map(([job, state]) => [cell(run(job)), cell(dotted(state))])]) + after);

  it("a new row's dot takes its state's colour, and its words none", async () => {
    const { states } = await savedWith(file(gap), under("Shed", "| Roof | ● Late |"));
    expect(states["Roof"]).toBe(states["Drain"]);
  });

  it("a state only a line of dots under the table names takes that dot", async () => {
    const line = `<w:p>${run("● ", FILLS["Late"])}${run("Late: act today, ")}${run("● ", FILLS["Parked"])}${run("Parked: no crew")}</w:p>`;
    const { states } = await savedWith(file(line), (t) => under("Shed", "| Roof | ● Parked |")(t).replace(/(Gutter \| .*)Due/u, "$1Parked"));
    const parked = states["Drain"]?.replace("C0392B", "8E7CC3").replace("Late", "Parked");
    expect([states["Gutter"], states["Roof"]]).toEqual([parked, parked]);
  });
});

type Key = (s: XSheet) => void;
const fillOf = (state: string): { v: string; s: { fill: string } } => ({ v: state, s: { fill: FILLS[state] ?? "" } });
/** A sheet of jobs with `key` on it or on a second sheet, its second job's state typed over with Parked: that cell's fill. */
const parkedFill = async (key: Key, apart: boolean): Promise<{ fill: string; said: string }> => {
  const { fills, said } = await changed(JOBS, key, apart, "Parked", "B3");
  return { fill: fills[0] ?? "", said };
};
/** A sheet of `rows` with `key`, its second job's state typed over with `to`: the fills of the cells `at`. */
async function changed(rows: typeof JOBS | readonly (readonly [string, string])[], key: Key, apart: boolean, to: string, ...at: string[]): Promise<{ fills: string[]; said: string }> {
  const s = new XSheet("Jobs");
  s.line(1, 1, [{ v: "Job" }, { v: "State" }]);
  rows.forEach(([job, state], k) => s.line(k + 2, 1, [{ v: job }, fillOf(state)]));
  const other = new XSheet("Key");
  key(apart ? other : s);
  const file = bookFile("Jobs.xlsx", apart ? [s, other] : [s]);
  await runAo(["open", file], { PATH: "" });
  const lines = join(`${file}.ao`, "sheets/Jobs.md");
  writeFileSync(lines, readFileSync(lines, "utf8").replace("Gutter | Due", `Gutter | ${to}`));
  const said = (await runAo(["save", file], { PATH: "" })).text;
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const fillAt = (a1: string): string => {
    const c = m.model.sheets[0]?.cells.get(Number(a1.slice(1)), a1.charCodeAt(0) - 64);
    return (c === undefined ? undefined : m.model.styles.classOf(c.xf)?.fill) ?? "none";
  };
  return { fills: at.map(fillAt), said };
}

describe("a sheet's list with a key", () => {
  it.each([
    ["under it, a state a cell", false, "B12", (s: XSheet) => Object.keys(FILLS).forEach((state, k) => s.line(k + 9, 2, [fillOf(state)]))],
    ["beside it, a coloured cell before each state", false, "E4", (s: XSheet) => Object.keys(FILLS).forEach((state, k) => s.line(k + 1, 5, [{ v: "", s: { fill: FILLS[state] ?? "" } }, { v: `${state}: see the plan` }]))],
    ["on a sheet of its own", true, "Key!A4", (s: XSheet) => Object.keys(FILLS).forEach((state, k) => s.line(k + 1, 1, [fillOf(state), { v: "see the plan" }]))],
  ])("%s gives a state only it names its colour", async (_, apart, at, key) => {
    const { fill, said } = await parkedFill(key, apart);
    expect(fill).toBe("8E7CC3");
    expect(said).toContain(`B3 takes fill 8E7CC3, as "Parked" has in ${at}`);
  });

  it("that names colours and says beside each what it is for gives that state its colour", async () => {
    const key = (s: XSheet): void => NAMES.forEach(([name, state], k) => s.line(k + 1, 5, [{ ...fillOf(state), v: name }, { v: state }]));
    expect((await parkedFill(key, false)).fill).toBe("8E7CC3");
  });

  it("beside it whose rows run as the list's do keeps its colours", async () => {
    const rows = [["Drain", "Late"], ["Gutter", "Due"], ["Porch", "Done"], ["Fence", "Parked"], ["Shed", "Parked"]] as const;
    const key = (s: XSheet): void => ["Late", "Due", "Done"].forEach((state, k) => s.line(k + 2, 5, [{ ...fillOf(state), v: "" }, { v: `${state}: see the plan` }]));
    const { fills } = await changed(rows, key, false, "Late", "B3", "E3");
    expect(fills).toEqual(["C0392B", "F6B26B"]);
  });
});
