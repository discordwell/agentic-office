// Items typed in a cell the file has. "1. " before a cell paragraph's words makes it a numbered item, as it does a body
// line, the cell's own first paragraph as well as those added below it, so the cell holds one list from 1, where it
// held a typed "1." above a list that began at 2.; and "- " makes each a bullet of one list, where the paragraphs added
// below the first came out plain. Where the document numbers a cell by hand, every number typed there is words.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { aoMade, para, savedWith, SAVES } from "./testing/lists.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** Each paragraph of the table cell that holds `words`: its list's w:numId, "none" for none. */
function listsIn(file: string, words: string): string[] {
  const cells = [...mainXml(file).matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((m) => m[0]);
  const cell = cells.find((c) => c.includes(words)) ?? "";
  return [...cell.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) => {
    const now = p.replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/u, "");
    return /<w:numId w:val="(\d+)"/u.exec(now)?.[1] ?? "none";
  });
}

/** The run that holds `words`. */
const runOf = (file: string, words: string): string =>
  mainXml(file)
    .split(/(?=<w:r[ >])/u)
    .find((r) => r.includes(`>${words}<`)) ?? "";

/** The row that holds `words` in the folder laid out anew, its anchors and tags off. */
async function rowOf(file: string, words: string): Promise<string> {
  const rows = (await reopenedLines(file)).filter((l) => /^\{[0-9a-z]{6}\} \|/u.test(l));
  const row = rows.find((l) => l.includes(words)) ?? "";
  return row.replace(/\{[0-9a-z]{6}\} |\[List \w+\] /gu, "");
}

/** A file ao made whose table's second row has a job and this cell. */
const plan = (cell: string): Promise<string> =>
  aoMade("Yard plan.docx", ["# Yard plan", "| Job | Steps |", `| gate | ${cell} |`]);

/** The save's edit: `from` in a line written `to`. */
const swap = (from: string, to: string) => (lines: string[]) =>
  lines.map((l) => l.replace(from, to));

const cellXml = (...words: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${words.map((w) => para(w)).join("")}</w:tc>`;
const rowXml = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;

/** A file of another tool whose cells and lines are numbered by hand: the numbers are typed words. */
const byHand = (): string =>
  wordFile(
    "Yard rules.docx",
    `${para("Yard rules.")}${para("1. shut the gate.")}${para("2. rinse the pails.")}<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${[
      rowXml(cellXml("Rule"), cellXml("Steps")),
      rowXml(cellXml("1. sweep"), cellXml("daily")),
      rowXml(cellXml("2. mend"), cellXml("1. sort the nails.", "2. hang the saw.")),
    ].join("")}</w:tbl>${para("After the table.")}`,
  );

describe.each(SAVES)("items typed in a cell the file has, saved $how", ({ flags }) => {
  it("1. to 3. typed for its one plain paragraph are one list from 1", async () => {
    const file = await plan("see below");
    const typed = "1. lift the latch. ¶ 2. oil the hinge. ¶ 3. paint the rail.";
    await savedWith(file, flags, swap("see below", typed));
    const lists = listsIn(file, "oil the hinge.");
    expect(lists[0]).toMatch(/^\d+$/u);
    expect(lists).toEqual([lists[0], lists[0], lists[0]]);
    expect(await rowOf(file, "oil the hinge.")).toBe(
      "| gate | - ⟨1.⟩ lift the latch. ¶ - ⟨2.⟩ oil the hinge. ¶ - ⟨3.⟩ paint the rail. |",
    );
  });

  it("the same numbers in words of a face of their own are one list from 1, each in that face", async () => {
    const file = await plan("see below");
    const face = (w: string): string => `[${w}]{Georgia 9 pt}`;
    const typed = [face("1. lift the latch."), face("2. oil the hinge.")].join(" ¶ ");
    await savedWith(file, flags, swap("see below", typed));
    const lists = listsIn(file, "oil the hinge.");
    expect(lists[0]).toMatch(/^\d+$/u);
    expect(lists).toEqual([lists[0], lists[0]]);
    expect(await rowOf(file, "oil the hinge.")).toContain(
      "- ⟨1.⟩ lift the latch. ¶ - ⟨2.⟩ oil the hinge. |",
    );
    for (const words of ["lift the latch.", "oil the hinge."])
      expect(runOf(file, words)).toMatch(/w:ascii="Georgia"[\s\S]*<w:sz w:val="18"\/>/u);
  });

  it("bullets typed for its one plain paragraph are one list", async () => {
    const file = await plan("see below");
    await savedWith(file, flags, swap("see below", "- latch ¶ - hinge ¶ - rail"));
    const lists = listsIn(file, "hinge");
    expect(lists[0]).toMatch(/^\d+$/u);
    expect(lists).toEqual([lists[0], lists[0], lists[0]]);
    expect(await rowOf(file, "hinge")).toBe("| gate | - ⟨•⟩ latch ¶ - ⟨•⟩ hinge ¶ - ⟨•⟩ rail |");
  });

  it("numbers typed in an empty cell, or below a paragraph that stays, are one list from 1", async () => {
    const file = await aoMade("Yard plan.docx", [
      "| Job | Steps |",
      "| gate |  |",
      "| shed | In order: ¶ find the key |",
    ]);
    await savedWith(file, flags, (ls) =>
      ls.map((l) =>
        l
          .replace(/\| gate \| +\|/u, "| gate | 1. lift the latch. ¶ 2. oil the hinge. |")
          .replace("find the key", "1. find the key ¶ 2. lock up"),
      ),
    );
    expect(await rowOf(file, "gate")).toBe(
      "| gate | - ⟨1.⟩ lift the latch. ¶ - ⟨2.⟩ oil the hinge. |",
    );
    expect(await rowOf(file, "shed")).toBe(
      "| shed | In order: ¶ - ⟨1.⟩ find the key ¶ - ⟨2.⟩ lock up |",
    );
    const [first, ...rest] = listsIn(file, "lock up");
    expect(first).toBe("none");
    expect(rest).toEqual([rest[0], rest[0]]);
  });

  it("numbers typed on the cell's paragraphs and on new ones above and between them are one list from 1", async () => {
    const file = await plan("In order: ¶ oil the hinge. ¶ paint the rail.");
    await savedWith(file, flags, (ls) =>
      ls.map((l) =>
        l
          .replace(
            /(\{\w{6}\} )oil the hinge\./u,
            "1. lift the latch. ¶ $12. oil the hinge. ¶ 3. wait a day.",
          )
          .replace("paint the rail.", "4. paint the rail."),
      ),
    );
    const [first, ...lists] = listsIn(file, "wait a day.");
    expect(first).toBe("none");
    expect(lists[0]).toMatch(/^\d+$/u);
    expect(lists).toEqual([lists[0], lists[0], lists[0], lists[0]]);
    expect(await rowOf(file, "wait a day.")).toBe(
      "| gate | In order: ¶ - ⟨1.⟩ lift the latch. ¶ - ⟨2.⟩ oil the hinge. ¶ - ⟨3.⟩ wait a day. ¶ - ⟨4.⟩ paint the rail. |",
    );
  });

  it("numbers with a plain paragraph between them are all items, none typed beside a list", async () => {
    const file = await plan("see below");
    const typed = "1. lift the latch. ¶ Mind the dog. ¶ 2. oil the hinge.";
    await savedWith(file, flags, swap("see below", typed));
    expect(await rowOf(file, "Mind the dog.")).toBe(
      "| gate | - ⟨1.⟩ lift the latch. ¶ Mind the dog. ¶ - ⟨2.⟩ oil the hinge. |",
    );
  });

  it("a line of the body moved between two of them and typed as the second is the second item", async () => {
    const file = await aoMade("Yard plan.docx", [
      "# Yard plan",
      "oil the hinge.",
      "| Job | Steps |",
      "| gate | see below |",
    ]);
    await savedWith(file, flags, (ls) => {
      const line = ls.find((l) => l.endsWith("oil the hinge.")) ?? "";
      const second = line.replace("} ", "} 2. ");
      const typed = `1. lift the latch. ¶ ${second} ¶ 3. paint the rail.`;
      return ls.filter((l) => l !== line).map((l) => l.replace("see below", typed));
    });
    const lists = listsIn(file, "paint the rail.");
    expect(lists[0]).toMatch(/^\d+$/u);
    expect(lists).toEqual([lists[0], lists[0], lists[0]]);
    expect(await rowOf(file, "paint the rail.")).toBe(
      "| gate | - ⟨1.⟩ lift the latch. ¶ - ⟨2.⟩ oil the hinge. ¶ - ⟨3.⟩ paint the rail. |",
    );
  });

  it("three paragraphs the cell has, each made a bullet, are one list", async () => {
    const file = await plan("latch ¶ hinge ¶ rail");
    await savedWith(file, flags, (ls) =>
      ls.map((l) => (l.includes("latch") ? l.replace(/latch|hinge|rail/gu, "- $&") : l)),
    );
    const lists = listsIn(file, "hinge");
    expect(lists[0]).toMatch(/^\d+$/u);
    expect(lists).toEqual([lists[0], lists[0], lists[0]]);
  });

  it("a number typed below numbers the document types by hand is words, as theirs are", async () => {
    const file = byHand();
    await savedWith(file, flags, swap("2. hang the saw.", "2. hang the saw. ¶ 3. bar the door."));
    expect(listsIn(file, "bar the door.")).toEqual(["none", "none", "none"]);
    expect(await rowOf(file, "bar the door.")).toBe(
      "| 2. mend | 1. sort the nails. ¶ 2. hang the saw. ¶ 3. bar the door. |",
    );
  });

  it("a row moved, and a line moved into a cell, keep the numbers typed in them by hand", async () => {
    const file = byHand();
    await savedWith(file, flags, (ls) => {
      const row = ls.find((l) => l.includes("1. sweep")) ?? "";
      const line = ls.find((l) => l.includes("2. rinse the pails.")) ?? "";
      const left = ls.filter((l) => l !== row && l !== line);
      const at = left.findIndex((l) => l.includes("2. mend"));
      const moved = row.replace("daily", `daily ¶ ${line}`);
      return [...left.slice(0, at + 1), moved, ...left.slice(at + 1)];
    });
    expect(await rowOf(file, "sweep")).toBe("| 1. sweep | daily ¶ 2. rinse the pails. |");
    expect(listsIn(file, "sweep")).toEqual(["none"]);
    expect(listsIn(file, "rinse the pails.")).toEqual(["none", "none"]);
  });
});

it("a cell's typed number refused with its row is still in the line to write instead", async () => {
  const file = await plan("see below");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, swap("see below", "1. lift the latch. ¶ 2. see [the map](https://example.org)."));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(1);
  expect(saved.text).toMatch(/write instead: .*\| gate \| 1\. lift the latch\. ¶ 2\. see the map\. \|/u);
  expect(bodyLines(file).some((l) => l.includes("| gate | 1. lift the latch."))).toBe(true);
});
