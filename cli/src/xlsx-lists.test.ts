// A drop-down list's choices on its format.md line: new choices typed after `takes one of:`, or a new range in its
// `(from …)`, are written as the list's own, as Excel writes them; a cell that holds a value the list no longer offers
// is named; and a line no save can write says which line can, or that none can.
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
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(at(file, path), "utf8");
function edit(file: string, path: string, change: (text: string) => string): void {
  const was = read(file, path);
  const now = change(was);
  expect(now).not.toBe(was);
  writeFileSync(at(file, path), now);
}

/**
 * Sheet "Plan": A2:A4 take Yes or No, typed into their rule, and hold Yes, No, Yes; C2 takes one of D1:E1 (Base, Low)
 * and holds Base, with Late in F1 beside them; G2:G4 hold a highlight when over 5.
 */
function plan(): XSheet {
  const s = new XSheet("Plan");
  s.put(1, 1, { v: "Done" });
  s.line(1, 3, [{ v: "Case" }, { v: "Base" }, { v: "Low" }, { v: "Late" }]);
  s.put(2, 1, { v: "Yes" });
  s.put(2, 3, { v: "Base" });
  s.put(3, 1, { v: "No" });
  s.put(4, 1, { v: "Yes" });
  for (let r = 2; r <= 4; r++) s.put(r, 7, { v: r * 2 });
  s.validations.push({ sqref: "A2:A4", type: "list", formula1: '"Yes,No"' });
  s.validations.push({ sqref: "C2", type: "list", formula1: "$D$1:$E$1" });
  s.conditional.push({ sqref: "G2:G4", formula: "G2>5", dxf: "good" });
  return s;
}

async function opened(): Promise<string> {
  const file = bookFile("Plan.xlsx", [plan()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The saved file's lists, each as its cells and its formula1. */
function listsOf(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return (m.model.sheets[0]?.validations ?? []).map(
    (v) =>
      `${v.at.map((a) => `${a.top}:${a.left}-${a.bottom}:${a.right}`).join(" ")} ${v.formula1}`,
  );
}

describe("a drop-down list's line", () => {
  it("takes new choices typed after takes one of, written into the rule as Excel writes them", async () => {
    const file = await opened();
    edit(file, "format.md", (t) =>
      t.replace(
        /^validation A2:A4: takes one of: Yes, No$/mu,
        "validation A2:A4: takes one of: Yes, No, Maybe",
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(listsOf(file)).toContain('2:1-4:1 "Yes,No,Maybe"');
    expect(read(file, "format.md")).toMatch(/^validation A2:A4: takes one of: Yes, No, Maybe$/mu);
  });

  it("takes a new range in its (from …), written as the cells the list reads", async () => {
    const file = await opened();
    edit(file, "format.md", (t) =>
      t.replace(
        /^validation C2: takes one of: Base, Low \(from \$D\$1:\$E\$1\)$/mu,
        "validation C2: takes one of: Base, Low, Late (from $D$1:$F$1)",
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(listsOf(file)).toContain("2:3-2:3 $D$1:$F$1");
    expect(read(file, "format.md")).toMatch(
      /^validation C2: takes one of: Base, Low, Late \(from \$D\$1:\$F\$1\)$/mu,
    );
  });

  it("names each of its cells that holds a value the new list no longer offers", async () => {
    const file = await opened();
    edit(file, "format.md", (t) =>
      t.replace(
        /^validation A2:A4: takes one of: Yes, No$/mu,
        "validation A2:A4: takes one of: Yes, Maybe",
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    const named = saved.text.split("\n").filter((l) => l.includes("does not offer"));
    expect(named).toHaveLength(1);
    expect(named[0]).toContain('A3 "No"');
    expect(named[0]).not.toMatch(/A2 "|A4 "/u);
  });

  it("names no cell off the list when the same save writes the list's new choice into it", async () => {
    const file = await opened();
    edit(file, "format.md", (t) =>
      t.replace(
        /^validation A2:A4: takes one of: Yes, No$/mu,
        "validation A2:A4: takes one of: Yes, No, Maybe",
      ),
    );
    edit(file, "sheets/Plan.md", (t) =>
      t.replace(/^2 \| Yes /mu, "2 | Maybe ").replace(/^A2: Yes$/mu, "A2: Maybe"),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toMatch(/not one of its list's choices|does not offer/u);
  });

  it("refuses new choices beside an unchanged range, and names the lines that give them", async () => {
    const file = await opened();
    edit(file, "format.md", (t) =>
      t.replace(
        /^validation C2: takes one of: Base, Low \(from \$D\$1:\$E\$1\)$/mu,
        "validation C2: takes one of: Base, Low, Late (from $D$1:$E$1)",
      ),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/widen the range in `\(from …\)`.*or drop `\(from …\)`/u);
    expect(listsOf(file)).toContain("2:3-2:3 $D$1:$E$1");
  });

  it("refuses a range of more than one row and more than one column, which Excel's list does not read", async () => {
    const file = await opened();
    edit(file, "format.md", (t) => t.replace("(from $D$1:$E$1)", "(from $D$1:$F$2)"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/^- format\.md line \d+: validation C2: .*more than one row/mu);
    expect(listsOf(file)).toContain("2:3-2:3 $D$1:$E$1");
  });
});

describe("a rule line no save can write", () => {
  it("says which line can, or that none can, and leaves nothing to say in the reply", async () => {
    const file = await opened();
    edit(file, "format.md", (t) =>
      t
        .replace(/^conditional G2:G4: .*$/mu, "conditional G2:G4: icon set")
        .replace(/^## Plan$/mu, "## Plan\nvalidation B2:B4: takes only small boats"),
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    const refused = saved.text
      .split("\n")
      .filter((l) => /^- format\.md line \d+: (conditional|validation) /u.test(l));
    expect(refused).toHaveLength(2);
    for (const line of refused) {
      expect(line).toMatch(/no line |no validation rule /u);
      expect(line).not.toMatch(/in your reply|in Excel/u);
    }
  });
});
