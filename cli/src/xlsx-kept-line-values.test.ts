// A line a save refuses stays in the folder as written while the rest of the save changes what its cells are worked
// out from: the values it shows are the ones the file holds now, so the next save, the line mended, finds no value
// typed after a → that nobody typed, and a cell the agent never touched is not taken for one it rewrote.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ao = (...args: string[]) => runAo(args, NO_RENDERER);
const TYPED = /typed after its →|written after its →/u;

/** A new workbook saved with `lines` as its sheet's file; then `edit` made to that file as laid out. */
async function edited(lines: readonly string[], edit: (text: string) => string) {
  const file = written("Skiffs.xlsx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const path = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(path, `${lines.join("\n")}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  const change = (to: (text: string) => string): void => {
    const text = readFileSync(path, "utf8");
    expect(to(text)).not.toBe(text);
    writeFileSync(path, to(text));
  };
  change(edit);
  return { file, change, line: (at: RegExp) => at.exec(readFileSync(path, "utf8"))?.[0] ?? "" };
}

/** Five skiffs' dabs, each its share of B1, with a remark worked out from it. */
const TABLE = [
  "A1: Dabs a pail",
  "B1: 12",
  "## A3:C8: a row a line · header row 3",
  "3 | Skiff | Landed | Heft",
  "B4:B8: =$B$1*4",
  'C4:C8: =IF(B4>47,"Brimming","Meagre")',
  ...["Limpet", "Whelk", "Cockle", "Sprat", "Dab"].map((s, k) => `${k + 4} | ${s} |  | `),
];

describe("a line kept after a refusal", () => {
  it("shows what its row's cells come to now, and is mended with no word on them", async () => {
    const { file, change, line } = await edited(TABLE, (t) =>
      t.replace("B1: 12", "B1: 11").replace(/^(4 \| Limpet \| → 48) \| → Brimming$/mu, '$1 | ="Shifted. "&F(B4>47,"Brimming","Meagre")'),
    );
    expect((await ao("save", file)).exit).toBe(1);
    expect(line(/^4 \| .*$/mu)).toBe('4 | Limpet | → 44 | ="Shifted. "&F(B4>47,"Brimming","Meagre")');
    change((t) => t.replace("&F(", "&IF("));
    const mended = await ao("save", file);
    expect(mended.exit).toBe(0);
    expect(mended.text).not.toMatch(TYPED);
    expect(line(/^4 \| .*$/mu)).toBe('4 | Limpet | → 44 | ="Shifted. "&IF(B4>47,"Brimming","Meagre") → Shifted. Meagre');
  });

  it("keeps a value the agent typed after a →, which the next save names", async () => {
    const { file, change, line } = await edited(TABLE, (t) =>
      t.replace("B1: 12", "B1: 11").replace("4 | Limpet | → 48 | → Brimming", '4 | Limpet | → 99 | =F("x")'),
    );
    await ao("save", file);
    expect(line(/^4 \| .*$/mu)).toBe('4 | Limpet | → 99 | =F("x")');
    change((t) => t.replace('=F("x")', "Shifted"));
    expect((await ao("save", file)).text).toMatch(/B4 shows 44, not the 99 typed after its →/u);
  });

  it("shows them on a cell's own line, whose formula the agent changed before the old value", async () => {
    const { file, line } = await edited(["A1: 12", "A2: =A1*4"], (t) =>
      t.replace("A1: 12", "A1: 11").replace("A2: =A1*4 → 48", "A2: =F(A1*4 → 48"),
    );
    expect((await ao("save", file)).exit).toBe(1);
    expect(line(/^A2: .*$/mu)).toBe("A2: =F(A1*4 → 44");
  });

  it("shows them at the numbers the save's inserts leave", async () => {
    const { file, line } = await edited(TABLE, (t) =>
      t
        .replace("B1: 12", "B1: 11")
        .replace("5 | Whelk | → 48 | → Brimming", "5 | Whelk | → 48 | =F(")
        .replace(/^(4 \| .*)$/mu, "$1\n+ | Winkle | 30 | Meagre"),
    );
    expect((await ao("save", file)).exit).toBe(1);
    expect(line(/^\d+ \| Whelk .*$/mu)).toBe("6 | Whelk | → 44 | =F(");
  });
});
