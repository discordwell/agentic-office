// Several conditional formats on the same cells, as a traffic light is, each an element of its own in the file with the
// same range. A line of format.md changes, moves or removes its own rule alone, and a column filled beside the range
// grows every one of them; each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { formatA1 } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const save = (file: string) => runAo(["save", file], NO_RENDERER);

/** Shells by weight and price, with a rule for the heavy, one for the light and one for those of 5, all on A2:C5. */
async function shells(): Promise<string> {
  const s = new XSheet("Shells");
  s.line(1, 1, ["Shell", "Weight", "Price"].map((v) => ({ v, s: "header" })));
  for (const [k, [name, weight]] of (["Whelk 9", "Cockle 2", "Conch 12", "Cowrie 5"].map((x) => x.split(" ")) as [string, string][]).entries())
    s.line(k + 2, 1, [{ v: name }, { v: Number(weight) }, { v: 3 + k }]);
  s.conditional.push(
    { sqref: "A2:C5", formula: "$B2>8", dxf: "good" },
    { sqref: "A2:C5", formula: "$B2<4", dxf: "alert" },
    { sqref: "A2:C5", formula: "$B2=5", dxf: "bold" },
  );
  const file = bookFile("Shells.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  expect(rules(file)).toEqual(["A2:C5 $B2>8", "A2:C5 $B2<4", "A2:C5 $B2=5"]);
  return file;
}

/** The saved file's rules in their order, each its cells and its test. */
function rules(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return (m.model.sheets[0]?.conditional ?? [])
    .toSorted((a, b) => (a.rules[0]?.priority ?? 0) - (b.rules[0]?.priority ?? 0))
    .map((c) => `${c.at.map((a) => formatA1(a, null)).join(" ")} ${c.rules.flatMap((r) => r.formulas).join("; ")}`);
}

function change(file: string, path: string, how: (text: string) => string): void {
  const at = join(`${file}.ao`, path);
  const was = readFileSync(at, "utf8");
  const now = how(was);
  expect(now).not.toBe(was);
  writeFileSync(at, now);
}
const format = (file: string, how: (text: string) => string): void => change(file, "format.md", how);
const add = (file: string, ...lines: readonly string[]): void =>
  change(file, "sheets/Shells.md", (t) => `${t.trimEnd()}\n${lines.join("\n")}\n`);

describe("several conditional formats on one range", () => {
  it("all grow over a column filled beside it", async () => {
    const file = await shells();
    add(file, "D2:D5: =B2*C2");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rules(file)).toEqual(["A2:D5 $B2>8", "A2:D5 $B2<4", "A2:D5 $B2=5"]);
    expect(saved.text.match(/now covers Shells!A2:D5/gu)).toHaveLength(1);
  });

  it("all grow over a column and then a row filled beside it in the same save", async () => {
    const file = await shells();
    add(file, "D2:D5: =B2*C2", "A6:D6: =1+1");
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rules(file)).toEqual(["A2:D6 $B2>8", "A2:D6 $B2<4", "A2:D6 $B2=5"]);
  });

  it("all go where their lines are taken out", async () => {
    const file = await shells();
    format(file, (t) => t.replace(/^conditional .*\n/gmu, ""));
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rules(file)).toEqual([]);
  });

  it("lose the one whose line is taken out, and no other", async () => {
    const file = await shells();
    format(file, (t) => t.replace(/^conditional .*\$B2<4\n/mu, ""));
    expect((await save(file)).exit).toBe(0);
    expect(rules(file)).toEqual(["A2:C5 $B2>8", "A2:C5 $B2=5"]);
  });

  it("move, take other words and go, each by its own line in one save", async () => {
    const file = await shells();
    format(file, (t) =>
      t
        .replace(/^conditional A2:C5(: .*\$B2<4)$/mu, "conditional A2:B5$1")
        .replace("$B2>8", "$B2>9")
        .replace(/^conditional .*\$B2=5\n/mu, ""),
    );
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rules(file)).toEqual(["A2:C5 $B2>9", "A2:B5 $B2<4"]);
  });

  it("keep their places where one goes in the save that puts rows in and grows another over them", async () => {
    const file = await shells();
    add(file, "insert 2 rows after 5", "A6: Limpet", "B6: 1", "C6: 2", "A7: Whelk", "B7: 10", "C7: 4");
    format(file, (t) =>
      t.replace(/^conditional .*\$B2>8\n/mu, "").replace(/^conditional A2:C5(: .*\$B2<4)$/mu, "conditional A2:B7$1"),
    );
    const saved = await save(file);
    expect(saved.exit, saved.text).toBe(0);
    expect(rules(file)).toEqual(["A2:B7 $B2<4", "A2:C7 $B2=5"]);
  });
});
