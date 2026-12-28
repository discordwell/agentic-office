// A column put in beside cells whose fills go with their own words, Jetty and Pontoon each in a fill of its own: its
// cells take the fill of the row's cells that show no state, not their neighbours', and the look of a word that column
// has where they say it. Rows wholly in their state's colour keep it across the new column. Word and workbooks.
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

const FILLS: Readonly<Record<string, string>> = { Jetty: "9FC5E8", Pontoon: "D5A6BD" };
const BOATS = [
  ["Tern", "Jetty", "nine"],
  ["Plover", "Pontoon", "eleven"],
  ["Dunlin", "Jetty", "seven"],
  ["Knot", "Pontoon", "twelve"],
] as const;
/** What each row's new cell says, by the row's first word. */
const BERTHS: Readonly<Record<string, string>> = { Boat: "Berth", Tern: "West", Plover: "East", Dunlin: "Pontoon", Knot: "North" };

const cell = (text: string, fill = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
type Fills = (row: string, k: number) => string;
const placeOnly: Fills = (place, k) => (k === 1 ? (FILLS[place] ?? "") : "");
const boats = (fills: Fills = placeOnly): string => {
  const rows = [
    ["Boat", "Place", "Length"].map((t) => cell(t, "1F3A5F")),
    ...BOATS.map((r) => r.map((t, k) => cell(t, fills(r[1], k)))),
  ];
  return wordFile(
    "Boats.docx",
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl><w:p/>`,
  );
};
const nameOf = (line: string): string => /\| (?:\[shaded \w+\] )?(\w+)/u.exec(line)?.[1] ?? "";
/** The body with each row's new cell after its second, and then `edit`. */
async function berthed(file: string, flags: readonly string[], edit = (l: string): string => l): Promise<string[]> {
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    lines.map((l) => {
      const berth = BERTHS[nameOf(l)];
      return berth === undefined ? l : edit(l.split(" | ").toSpliced(3, 0, berth).join(" | "));
    }),
  );
  await runAo(["save", file, ...flags], {});
  return (await reopenedLines(file)).filter((l) => l.startsWith("{") && BERTHS[nameOf(l)] !== undefined);
}
/** The body with each row's new cell after its second and the row of `gone` taken out, saved. */
async function berthedLess(file: string, gone: string, flags: readonly string[]): Promise<void> {
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    lines.flatMap((l) => {
      const berth = BERTHS[nameOf(l)];
      if (berth === undefined) return [l];
      return nameOf(l) === gone ? [] : [l.split(" | ").toSpliced(3, 0, berth).join(" | ")];
    }),
  );
  await runAo(["save", file, ...flags], {});
}
/** Every pending change of the file decided by its own line, and that saved. */
async function decided(file: string, choice: "accept" | "reject"): Promise<void> {
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace(/^(\s*↳ (?:your )?)pending /u, `$1${choice} `)));
  await runAo(["save", file], {});
}
const cellsAt = (rows: readonly string[], k: number): string[] => rows.map((r) => r.split(" | ")[k + 1] ?? "");

describe.each(SAVES)("a column put in a Word table beside its coloured names, $how", ({ flags }) => {
  it("takes the names' fill nowhere but where it says one of them", async () => {
    const rows = await berthed(boats(), flags);
    expect(cellsAt(rows, 1)).toEqual(["[shaded 1F3A5F] Place", "[shaded 9FC5E8] Jetty", "[shaded D5A6BD] Pontoon", "[shaded 9FC5E8] Jetty", "[shaded D5A6BD] Pontoon"]);
    expect(cellsAt(rows, 2)).toEqual(["[shaded 1F3A5F] Berth", "West", "East", "[shaded D5A6BD] Pontoon", "North"]);
  });
});

describe("a column put in a Word table", () => {
  it("takes the fill its row's other cells have", async () => {
    const rows = await berthed(boats((place, k) => (k === 1 ? (FILLS[place] ?? "") : "F3F3F3")), []);
    expect(cellsAt(rows, 2).slice(1, 3)).toEqual(["[shaded F3F3F3] West", "[shaded F3F3F3] East"]);
  });

  it("keeps the colour of rows wholly in their state's", async () => {
    const rows = await berthed(boats((place) => FILLS[place] ?? ""), []);
    expect(cellsAt(rows, 2).slice(1, 3)).toEqual(["[shaded 9FC5E8] West", "[shaded D5A6BD] East"]);
  });

  it("a state typed over as a column goes takes its own fill", async () => {
    const file = boats();
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("Tern | [shaded 9FC5E8] Jetty", "Tern | [shaded 9FC5E8] Pontoon").replace(/ \| [^|]+ \|$/u, " |")));
    await runAo(["save", file], {});
    const rows = (await reopenedLines(file)).filter((l) => BERTHS[nameOf(l)] !== undefined);
    expect(cellsAt(rows, 1)[1]).toBe("[shaded D5A6BD] Pontoon |");
  });

  it.each(SAVES)("as a row goes, saved $how, gives each row that stays its own look", async ({ flags }) => {
    const file = boats();
    await berthedLess(file, "Plover", flags);
    await decided(file, "accept");
    const rows = (await reopenedLines(file)).filter((l) => /^\{\w+\} \| (?:Tern|Plover|Dunlin|Knot) /u.test(l));
    expect(cellsAt(rows, 0)).toEqual(["Tern", "Dunlin", "Knot"].map((n) => expect.stringMatching(new RegExp(`${n}$`, "u"))));
    expect(cellsAt(rows, 2)).toEqual(["West", "[shaded D5A6BD] Pontoon", "North"]);
  });

  it("as a row goes, tracked and rejected, leaves the table as it was", async () => {
    const file = boats();
    const was = (await reopenedLines(file)).filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{\w+\} /u, ""));
    await berthedLess(file, "Plover", ["--track"]);
    await decided(file, "reject");
    expect((await reopenedLines(file)).filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{\w+\} /u, ""))).toEqual(was);
  });

  it.each(SAVES)("beside a new row, saved $how, gives the row's cells the same looks", async ({ flags }) => {
    const file = boats();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) => {
        const berth = BERTHS[nameOf(l)];
        if (berth === undefined) return [l];
        const row = l.split(" | ").toSpliced(3, 0, berth).join(" | ");
        return berth === "North" ? [row, "| Teal | Jetty | Pontoon | six |", "| Smew | Pontoon | South | six |"] : [row];
      }),
    );
    await runAo(["save", file, ...flags], {});
    const rows = (await reopenedLines(file)).filter((l) => /^\{\w+\} \| (?:Knot|Teal|Smew) /u.test(l));
    expect(cellsAt(rows, 1)).toEqual(["[shaded D5A6BD] Pontoon", "[shaded 9FC5E8] Jetty", "[shaded D5A6BD] Pontoon"]);
    expect(cellsAt(rows, 2)).toEqual(["North", "[shaded D5A6BD] Pontoon", "South"]);
  });

  it("keeps a fill its line gives a cell, and a state typed over beside it takes its own", async () => {
    const rows = await berthed(boats(), [], (l) => l.replace("East", "[shaded FFE599] East").replace("Jetty | West", "Pontoon | West"));
    expect(cellsAt(rows, 2)[2]).toBe("[shaded FFE599] East");
    expect(cellsAt(rows, 1)[1]).toBe("[shaded D5A6BD] Pontoon");
  });
});

/** The book's sheet with a column after B, its cells typed: each row's fills, by column. */
async function sheetBerthed(fills: Fills): Promise<string[]> {
  const s = new XSheet("Boats");
  s.line(1, 1, ["Boat", "Place", "Length"].map((v) => ({ v })));
  BOATS.forEach((r, n) => s.line(n + 2, 1, r.map((v, k) => (fills(r[1], k) === "" ? { v } : { v, s: { fill: fills(r[1], k) } }))));
  const file = bookFile("Boats.xlsx", [s]);
  await runAo(["open", file], { PATH: "" });
  const at = join(`${file}.ao`, "sheets/Boats.md");
  const typed = Object.values(BERTHS).map((t, k) => `C${k + 1}: ${t}`);
  writeFileSync(at, `${readFileSync(at, "utf8").trimEnd()}\ninsert 1 column after B\n${typed.join("\n")}\n`);
  await runAo(["save", file], { PATH: "" });
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  return [2, 3, 4, 5].map((row) =>
    [1, 2, 3, 4].map((col) => m.model.styles.classOf(sheet?.cells.get(row, col)?.xf ?? (0 as never))?.fill ?? "none").join(" "),
  );
}

describe("a column put in a sheet beside its coloured names", () => {
  it("takes the names' fill nowhere but where it says one of them", async () => {
    expect(await sheetBerthed(placeOnly)).toEqual([
      "none 9FC5E8 none none",
      "none D5A6BD none none",
      "none 9FC5E8 D5A6BD none",
      "none D5A6BD none none",
    ]);
  });

  it("keeps the colour of rows wholly in their state's", async () => {
    expect((await sheetBerthed((place) => FILLS[place] ?? ""))[0]).toBe("9FC5E8 9FC5E8 9FC5E8 9FC5E8");
  });
});
