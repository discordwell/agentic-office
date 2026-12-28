// A sheet's list whose cells' colours go with their words, each Red, Amber and Green in a fill of its own: a state
// typed over, a row typed again and a new row take the fill and the font that word has in the list. A look line of
// format.md stands, a colour rule is left to itself, and a list whose colours go with no words stays as it is.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const LOOKS: Readonly<Record<string, { fill: string; font?: { bold?: boolean; color: string } }>> = {
  Red: { fill: "C0392B", font: { bold: true, color: "FFFFFF" } },
  Amber: { fill: "F6B26B" },
  Green: { fill: "6AA84F", font: { color: "FFFFFF" } },
};
const JOBS = [
  ["Drain", "Red", 4],
  ["Gutter", "Amber", 2],
  ["Porch", "Red", 1],
  ["Fence", "Amber", 3],
  ["Shed", "Green", 5],
] as const;

/** Sheet "Jobs": a job, its state in that state's look, and its hours, a row each. */
function jobs(look: (state: string, k: number) => object | undefined = (state) => LOOKS[state]): XSheet {
  const s = new XSheet("Jobs");
  s.line(1, 1, ["Job", "State", "Hours"].map((v) => ({ v })));
  JOBS.forEach(([job, state, hours], k) => {
    const as = look(state, k);
    s.line(k + 2, 1, [{ v: job }, as === undefined ? { v: state } : { v: state, s: as }, { v: hours, s: { numFmt: "0.0" } }]);
  });
  return s;
}

/** The book laid out, its sheet's file and its format.md through these edits, and saved: what the save says. */
async function saved(
  file: string,
  sheet: (text: string) => string,
  format: (text: string) => string = (t) => t,
): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  for (const [path, edit] of [["sheets/Jobs.md", sheet], ["format.md", format]] as const) {
    const at = join(`${file}.ao`, path);
    writeFileSync(at, edit(readFileSync(at, "utf8")));
  }
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** Each job of the saved sheet, with its state and the fill and font the state's cell has. */
function states(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const text = (row: number, col: number): string => {
    const v = s?.cells.get(row, col)?.cached;
    return v?.kind === "text" ? v.s : "";
  };
  return Array.from({ length: (s?.used?.bottom ?? 1) - 1 }, (_, k) => k + 2).map((row) => {
    const c = s?.cells.get(row, 2);
    const look = c === undefined ? undefined : m.model.styles.classOf(c.xf);
    const font = look?.font;
    return [text(row, 1), text(row, 2), look?.fill ?? "none", ...(font?.bold === true ? ["bold"] : []), ...(font?.color === "FFFFFF" ? ["white"] : [])].join(" ");
  });
}

const DRAIN = "Drain Red C0392B bold white";
const GUTTER = "Gutter Amber F6B26B";
const PORCH = "Porch Red C0392B bold white";
const FENCE = "Fence Amber F6B26B";
const SHED = "Shed Green 6AA84F white";

describe("a sheet's list whose colours go with its states", () => {
  it("a state typed over takes the fill and the font its new word has", async () => {
    const file = bookFile("Jobs.xlsx", [jobs()]);
    const said = await saved(file, (t) =>
      t.replace("Gutter | Amber", "Gutter | Red").replace("Porch | Red", "Porch | Amber"),
    );
    expect(states(file)).toEqual([DRAIN, "Gutter Red C0392B bold white", "Porch Amber F6B26B", FENCE, SHED]);
    expect(said).toContain('B3 takes bold · color FFFFFF · fill C0392B, as "Red" has in B2');
  });

  it.each([
    ["a `+ |` line", "+ | Paint | Amber | 2\n+ | Roof | Paused | 1\n"],
    ["a row line", "7 | Paint | Amber | 2\n8 | Roof | Paused | 1\n"],
    ["an insert line", "insert 2 rows after 6\nA7: Paint\nB7: Amber\nC7: 2\nA8: Roof\nB8: Paused\nC8: 1\n"],
  ])("new rows by %s take their states' looks, and none where no row has the state", async (_, rows) => {
    const file = bookFile("Jobs.xlsx", [jobs()]);
    const said = await saved(file, (t) => t.replace(/^(6 \| Shed .*\n)/mu, `$1${rows}`));
    expect(states(file)).toEqual([
      DRAIN,
      GUTTER,
      PORCH,
      FENCE,
      SHED,
      "Paint Amber F6B26B",
      "Roof Paused none",
    ]);
    expect(said).toContain(
      'B8 takes no fill, as no other row says "Paused": `B8: fill RRGGBB` in format.md gives it one',
    );
  });

  it("a new row whose line of format.md is refused takes its state's look", async () => {
    const file = bookFile("Jobs.xlsx", [jobs()]);
    const said = await saved(
      file,
      (t) => t.replace(/^(6 \| Shed .*\n)/mu, "$1+ | Paint | Amber | 2\n"),
      (t) => `${t}\n## Jobs\nA7:C7: like A6:C6\n`,
    );
    expect(said).toContain('"A6:C6" names more than one cell');
    expect(states(file).at(-1)).toBe("Paint Amber F6B26B");
  });

  it("a row typed again under another keeps its state's look", async () => {
    const file = bookFile("Jobs.xlsx", [jobs()]);
    const said = await saved(file, (t) =>
      t.replace(/^2 \| Drain .*\n/mu, "").replace(/^(6 \| Shed .*\n)/mu, "$1+ | Drain | Red | 4\n"),
    );
    expect(states(file)).toEqual([GUTTER, PORCH, FENCE, SHED, DRAIN]);
    expect(said).toContain('as "Red" has in B4');
  });

  it("a new row under a row whose state the save changes takes its own state's look", async () => {
    const file = bookFile("Jobs.xlsx", [jobs()]);
    await saved(file, (t) =>
      t.replace(/^6 \| Shed .*\n/mu, "6 | Shed | Red | 5\n+ | Paint | Green | 2\n"),
    );
    expect(states(file).slice(4)).toEqual(["Shed Red C0392B bold white", "Paint Green 6AA84F white"]);
  });

  it("a look line of format.md for the cell stands", async () => {
    const file = bookFile("Jobs.xlsx", [jobs()]);
    await saved(
      file,
      (t) => t.replace("Gutter | Amber", "Gutter | Red"),
      (t) => `${t.trimEnd()}\nB3: fill 999999\n`,
    );
    expect(states(file)[1]).toBe("Gutter Red 999999");
  });

  it("a look line that gives a cell its state's own fill leaves it the state's font", async () => {
    const file = bookFile("Jobs.xlsx", [jobs()]);
    await saved(
      file,
      (t) => t.replace("Gutter | Amber", "Gutter | Red").replace(/^(6 \| Shed .*\n)/mu, "$1+ | Paint | Amber | 2\n"),
      (t) => `${t.trimEnd()}\nB3: fill C0392B\nB7: fill F6B26B\n`,
    );
    expect([states(file)[1], states(file)[5]]).toEqual(["Gutter Red C0392B bold white", "Paint Amber F6B26B"]);
  });

  it("a state's own look typed on a cell is no fault of the save, and as faint a look of another state is", async () => {
    const faint = "too faint to read";
    const typed = async (look: string): Promise<string> =>
      saved(bookFile("Jobs.xlsx", [jobs()]), (t) => t.replace("Gutter | Amber", "Gutter | Green"), (t) => `${t.trimEnd()}\nB3: ${look}\n`);
    expect(await typed("color FFFFFF · fill 6AA84F")).not.toContain(faint);
    expect(await typed("color FFFFFF · fill F6B26B")).toContain(faint);
  });
});

describe("a sheet's list whose colours go with no words", () => {
  it("a list a colour rule fills is left to the rule", async () => {
    const s = jobs(() => undefined);
    s.conditional.push({ sqref: "B2:B6", formula: 'B2="Red"', dxf: "good" });
    const file = bookFile("Jobs.xlsx", [s]);
    const said = await saved(file, (t) => t.replace("Gutter | Amber", "Gutter | Red"));
    expect(states(file)[1]).toBe("Gutter Red none");
    expect(said).not.toContain("takes");
  });

  it("a word in two fills says nothing of its colour", async () => {
    const fills = ["C0392B", "F6B26B", "3D85C6", "F6B26B", "6AA84F"];
    const file = bookFile("Jobs.xlsx", [jobs((_, k) => ({ fill: fills[k] }))]);
    await saved(file, (t) => t.replace("Gutter | Amber", "Gutter | Red"));
    expect(states(file)[1]).toBe("Gutter Red F6B26B");
  });
});
