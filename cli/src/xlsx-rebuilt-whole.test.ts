// A sheet rebuilt as fewer rows is written whole or not at all. A list rebuilt with one of its new rows refused lost its
// old rows with the save while the new ones were nowhere, and the folder was laid out again without either. A row moved
// stays where it was while its new line is not written; a row taken out beside a refused line of another row goes. A new
// row the save's time ran out before counts as one refused.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import type { Limit } from "./limit.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HULLS = ["Wherry", "Lugger", "Punt", "Skiff", "Dinghy", "Coracle"];

/** Sheet "Hulls": a header and six hulls with their hours; sheet "Pay": one rate; and `more`. */
async function opened(
  more: readonly XSheet[] = [],
): Promise<{ readonly file: string; readonly at: (path: string) => string }> {
  const s = new XSheet("Hulls");
  s.line(1, 1, [{ v: "Hull" }, { v: "Hours" }, { v: "Pay" }]);
  HULLS.forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: 3 + k }, { v: 22 * (3 + k) }]));
  const pay = new XSheet("Pay");
  pay.line(1, 1, [{ v: "Rate" }, { v: 22 }]);
  const file = bookFile("Hulls.xlsx", [s, pay, ...more]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return { file, at: (path) => join(`${file}.ao`, path) };
}

/** Sheet `n`'s filled cells, a row a line. */
function rows(file: string, n: number): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const cells = m.model.sheets[n]?.cells;
  return (cells?.rowNumbers() ?? []).map((r) =>
    (cells?.row(r) ?? [])
      .map(({ cached: v }) => (v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : ""))
      .join(" "),
  );
}

const OLD = ["Hull Hours Pay", ...HULLS.map((v, k) => `${v} ${3 + k} ${22 * (3 + k)}`)];

/** The list rebuilt: the last three hulls moved up to rows 2 to 4, and no line left for rows 5 to 7. */
const rebuilt = (bad: string): string =>
  ["## A1:C4: a row a line, its cells in columns A to C · header row 1", "1 | Hull | Hours | Pay", "2 | Skiff | 6 | 132", `3 | Dinghy | 7 | ${bad}`, "4 | Coracle | 8 | 176", ""].join("\n");

describe("a list rebuilt as fewer rows", () => {
  it("loses no row while one of its new lines is refused, and its file stays as written", async () => {
    const { file, at } = await opened();
    writeFileSync(at("sheets/Hulls.md"), rebuilt("=B3*NOSUCH(22)"));
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(exit).toBe(1);
    expect(rows(file, 0)).toEqual(OLD);
    expect(text).toMatch(/sheets\/Hulls\.md: the whole sheet: it waits, since the save takes out its rows 5 to 7/u);
    expect(text).toMatch(/line 4: C3 .*NOSUCH/u);
    expect(readFileSync(at("sheets/Hulls.md"), "utf8")).toBe(rebuilt("=B3*NOSUCH(22)"));
  });

  it("is written whole once that line is put right", async () => {
    const { file, at } = await opened();
    writeFileSync(at("sheets/Hulls.md"), rebuilt("=B3*NOSUCH(22)"));
    await runAo(["save", file], NO_RENDERER);
    writeFileSync(at("sheets/Hulls.md"), rebuilt("=B3*Pay!B1"));
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(exit, text).toBe(0);
    expect(rows(file, 0)).toEqual(["Hull Hours Pay", "Skiff 6 132", "Dinghy 7 154", "Coracle 8 176"]);
  });

  it("waits with its looks, while another sheet's lines are written", async () => {
    const { file, at } = await opened();
    writeFileSync(at("sheets/Hulls.md"), rebuilt("154 | 9 | 9"));
    writeFileSync(at("sheets/Pay.md"), readFileSync(at("sheets/Pay.md"), "utf8").replace("22", "24"));
    const looks = readFileSync(at("format.md"), "utf8").replace(/\n## (?:Hulls|Pay)$/gmu, "");
    writeFileSync(at("format.md"), `${looks}## Hulls\nC2:C4: number 0.00\n## Pay\nB1: bold\n`);
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(rows(file, 0)).toEqual(OLD);
    expect(rows(file, 1), text).toEqual(["Rate 24"]);
    expect(readFileSync(at("sheets/Hulls.md"), "utf8")).toBe(rebuilt("154 | 9 | 9"));
    expect(readFileSync(at("format.md"), "utf8")).toMatch(/## Hulls\nC2:C4: number 0\.00\n## Pay\nB1: bold/u);
  });
});

describe("a row taken out of a list", () => {
  /** The list with Lugger's line taken out, and one more line for `path`. */
  const saved = async (path: string, more: string): Promise<{ readonly text: string; readonly left: string[] }> => {
    const { file, at } = await opened();
    writeFileSync(at("sheets/Hulls.md"), readFileSync(at("sheets/Hulls.md"), "utf8").replace(/\n3 \| Lugger.*/u, ""));
    writeFileSync(at(path), `${readFileSync(at(path), "utf8").trimEnd()}\n${more}\n`);
    return { text: (await runAo(["save", file], NO_RENDERER)).text, left: rows(file, 0) };
  };

  it("stays while the new row it moved to is refused", async () => {
    const { text, left } = await saved("sheets/Hulls.md", "+ | Lugger | 4 | =NOSUCH(88)");
    expect(left, text).toEqual(OLD);
  });

  it("stays while its line on another sheet is refused", async () => {
    const { text, left } = await saved("sheets/Pay.md", "A4: Hull\n## A5:C5: a row a line\n5 | Lugger | 4 | =NOSUCH(88)");
    expect(left, text).toEqual(OLD);
  });

  it("goes where the line refused is another row's", async () => {
    const { text, left } = await saved("sheets/Hulls.md", "D7: =NOSUCH(88)");
    expect(left, text).toEqual(OLD.filter((l) => !l.startsWith("Lugger")));
  });
});

describe("a sheet deleted beside the one that takes its place", () => {
  it("stays while a line of the new sheet is refused", async () => {
    const { file, at } = await opened();
    writeFileSync(at("book.md"), `${readFileSync(at("book.md"), "utf8").replace("1. Hulls\n", "")}Boats\n`);
    writeFileSync(at("sheets/Boats.md"), "A1: Hull\nB1: Hours\nA2: Skiff\nB2: =NOSUCH(6)\n");
    const { text } = await runAo(["save", file], NO_RENDERER);
    const m = modelOf(new Uint8Array(readFileSync(file)));
    const names = typeof m === "string" ? [] : m.model.sheets.map((s) => s.name);
    expect(names, text).toContain("Hulls");
  });
});

/** A limit whose time has run out: a save's first pass over the book always goes, and no other does. */
const OUT: Limit = { seconds: 600, left: () => 0 };

describe("a list whose new rows a save's time ran out before", () => {
  const emptied = "5 |  |  | \n6 |  |  | \n7 |  |  | \n";
  const anew = "+ | Gig | 9 | 198\n+ | Yawl | 10 | 220\n";

  it("keeps the rows they stand in for, waits whole in its file, and is written by a save again", async () => {
    const { file, at } = await opened();
    const path = at("sheets/Hulls.md");
    const mine = `${readFileSync(path, "utf8").replace(/^5 \|[^]*$/mu, "")}${anew}${emptied}`;
    writeFileSync(path, mine);
    // A note anywhere sends the rows put in after the rest.
    writeFileSync(at("sheets/Pay.md"), `${readFileSync(at("sheets/Pay.md"), "utf8")}  note on B1: per hour\n`);
    const { text, exit } = await runAo(["save", file], NO_RENDERER, OUT);
    expect(exit).toBe(1);
    expect(rows(file, 0)).toEqual(OLD);
    expect(text).toMatch(/the whole sheet: it waits, since the save takes out its rows 5 to 7 and its time ran out .*: save again\.$/mu);
    expect(text).toMatch(/note on B1 added/u);
    expect(readFileSync(path, "utf8")).toBe(mine);
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit, again.text).toBe(0);
    expect(rows(file, 0).filter((r) => r.trim() !== "")).toEqual([...OLD.slice(0, 4), "Gig 9 198", "Yawl 10 220"]);
  });
});

describe("a row moved to a sheet that waits", () => {
  it("stays on its own sheet, though its new line has no fault", async () => {
    const shed = new XSheet("Shed");
    const kept = [["Hull", "Hours", "Pay"], ["Gig", 9, 198], ["Yawl", 10, 220], ["Ketch", 11, 242]];
    kept.forEach((cells, k) => shed.line(k + 1, 1, cells.map((v) => ({ v }))));
    const { file, at } = await opened([shed]);
    writeFileSync(at("sheets/Hulls.md"), rebuilt("=B3*NOSUCH(22)").replace("4 | Coracle | 8 | 176", "4 | Yawl | 10 | 220"));
    writeFileSync(at("sheets/Shed.md"), readFileSync(at("sheets/Shed.md"), "utf8").replace(/\n3 \| Yawl.*/u, ""));
    const { text } = await runAo(["save", file], NO_RENDERER);
    expect(rows(file, 0)).toEqual(OLD);
    expect(rows(file, 2), text).toEqual(kept.map((cells) => cells.join(" ")));
  });
});
