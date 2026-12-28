// One line of book.md at fault takes no other with it. A line with a name no sheet can take, and a second line of a
// name that has one, are refused alone: the sheets of the lines under it are added in their place with their cells,
// where each was refused with the line above it, and the sheet named twice stays where it stands, where its line was
// refused and the sheet moved to it. A sheet's line written over with another name, with a new file of that name
// beside the sheet's own, is one sheet to go and a new one in its place, where the new file's lines went on the old
// sheet's empty cells and the rest were refused as changed.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheets "Wigeon" and "Pintail", a count each, opened; `more` puts further cells on Pintail. */
async function opened(more: (pintail: XSheet) => void = () => undefined): Promise<string> {
  const wigeon = new XSheet("Wigeon");
  wigeon.line(1, 1, [{ v: "Wigeon seen" }, { v: 14 }]);
  const pintail = new XSheet("Pintail");
  pintail.line(1, 1, [{ v: "Pintail seen" }, { v: 6 }]);
  more(pintail);
  const file = bookFile("Hide.xlsx", [wigeon, pintail]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The save of book.md as `change` leaves it, with a file of its own for each new sheet. */
async function saved(
  file: string,
  change: (text: string) => string,
  sheets: Readonly<Record<string, string>>,
): Promise<string> {
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, change(readFileSync(book, "utf8")));
  for (const [name, text] of Object.entries(sheets))
    writeFileSync(join(`${file}.ao`, `sheets/${name}.md`), text);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

const under =
  (...lines: readonly string[]) =>
  (text: string): string =>
    `${text.trimEnd()}\n${lines.join("\n")}\n`;

/** Each sheet of the saved file in tab order: its name and the texts and numbers of its cells. */
function sheetsOf(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets.map((s) => {
    const cells = s.cells.rowNumbers().flatMap((r) => s.cells.row(r));
    const shown = cells.flatMap(({ cached: v }) =>
      v?.kind === "text" ? [v.s] : v?.kind === "number" ? [String(v.n)] : [],
    );
    return `${s.name}: ${shown.join(", ")}`;
  });
}

const [WIGEON, PINTAIL] = ["Wigeon: Wigeon seen, 14", "Pintail: Pintail seen, 6"];
const NEW = { Gadwall: "A1: Gadwall seen\nB1: 9\n", Smew: "A1: Smew seen\n" };

describe("a line of book.md with a name no sheet can take", () => {
  it("is refused alone, and the new sheets of the lines under it are added with their cells", async () => {
    const file = await opened();
    const text = await saved(file, under("3. Smew/Gadwall", "4. Gadwall", "5. Smew"), NEW);
    expect(sheetsOf(file)).toEqual([WIGEON, PINTAIL, "Gadwall: Gadwall seen, 9", "Smew: Smew seen"]);
    expect(text).toMatch(/book\.md line 4: 3\. Smew\/Gadwall: .*cannot name a sheet \(bad character\)/u);
    expect(text).not.toMatch(/no sheet /u);
  });

  it("keeps the lines that read the sheet it would add for the next save, naming that line", async () => {
    const file = await opened();
    const name = "Every duck seen from the north hide";
    const text = await saved(file, under(`3. ${name}`, "4. Smew"), {
      [name]: "A1: Seen\nB1: 20\n",
      Smew: `A1: Smew seen\nB1: ='${name}'!B1\n`,
    });
    expect(sheetsOf(file)).toEqual([WIGEON, PINTAIL, "Smew: Smew seen"]);
    expect(text).toMatch(/book\.md line 4: .*cannot name a sheet \(too long\)/u);
    expect(text).toMatch(/sheets\/Smew\.md line 2: .*waits for book\.md line 4/u);
  });
});

describe("a second line of a sheet's name", () => {
  it("is refused, naming the sheet's own line, and the sheet stays in its place", async () => {
    const file = await opened();
    const text = await saved(file, under("3. Wigeon", "4. Smew"), { Smew: NEW.Smew });
    expect(sheetsOf(file)).toEqual([WIGEON, PINTAIL, "Smew: Smew seen"]);
    expect(text).toMatch(/book\.md line 4: 3\. Wigeon: .*\(taken\).*line 2 is the line of Wigeon/u);
    expect(text).not.toMatch(/moved/u);
  });
});

describe("a rename the workbook does not allow", () => {
  it("is refused alone, and the new sheet under it is added after the sheet under its old name", async () => {
    const file = await opened((s) => s.put(3, 2, { f: "Wigeon!B1+(", v: 3 }));
    const text = await saved(
      file,
      (t) => t.replace(/^1\. Wigeon\b/mu, "1. Wigeon 2031").replace(/^2\. /mu, "2. Smew\n3. "),
      { Smew: NEW.Smew },
    );
    expect(sheetsOf(file)).toEqual([WIGEON, "Smew: Smew seen", `${PINTAIL}, 3`]);
    expect(text).toMatch(/book\.md line 2 .*: 1\. Wigeon 2031 · opens here: not written, since ao cannot read the formula in Pintail!B3/u);
  });
});

describe("a sheet's line written over with another name, a new file of that name beside its own", () => {
  it("is that sheet to go and the new one in its place, with every line of the new file", async () => {
    const file = await opened();
    const text = await saved(file, (t) => t.replace(/^1\. Wigeon\b.*/mu, "1. Gadwall"), {
      Gadwall: "A1: Gadwall seen\nB1: 9\nC1: by dawn\n",
    });
    expect(sheetsOf(file)).toEqual(["Gadwall: Gadwall seen, 9, by dawn", PINTAIL]);
    expect(text).toMatch(/Wigeon deleted/u);
    expect(text).not.toMatch(/not written/iu);
  });

  it("is a rename where the new file holds the sheet's own lines", async () => {
    const file = await opened();
    const lines = readFileSync(join(`${file}.ao`, "sheets/Wigeon.md"), "utf8");
    await saved(file, (t) => t.replace(/^1\. Wigeon\b/mu, "1. Gadwall"), {
      Gadwall: lines.replace("14", "15"),
    });
    expect(sheetsOf(file)).toEqual(["Gadwall: Wigeon seen, 15", PINTAIL]);
  });
});
