// ao look's lines on a table's break follow the rule the save keeps tables by (keptWhole): a short table is asked to
// keep on one page, and is not asked to split once kept whole and moved; a longer one is not asked to keep whole, and
// is asked to split once kept whole and moved.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { wordPages } from "./page-lines.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A tool library's folder: a heading, a line, a table of `rows` rows whose line is `head`, a closing line. */
function folderOf(rows: number, head: string): string {
  const folder = join(dirname(written("seed.txt", new Uint8Array())), "Tool shed.docx.ao");
  mkdirSync(folder, { recursive: true });
  const lines = [
    "{ppppp1} # Tool library",
    "{ppppp2} Returns are logged at the desk.",
    `{ttttt1} ${head === "" ? "" : `${head} `}⟦table · ${rows} rows × 2 columns · Table Grid⟧`,
    "{rrrrr0} | Tool | Lent to |",
    ...Array.from(
      { length: rows - 1 },
      (_, k) => `{rrrrr${k + 1}} | Rake ${k + 1} | Bay ${k + 1} |`,
    ),
    "{ppppp3} Tools go back by Sunday.",
  ];
  writeFileSync(join(folder, "body.md"), lines.join("\n"));
  return folder;
}

const drawn = (rows: number): string[] => [
  "Tool Lent to",
  ...Array.from({ length: rows - 1 }, (_, k) => `Rake ${k + 1} Bay ${k + 1}`),
];

/** What ao look says of the table split after its first `on` rows, and kept whole on page 2 below a page 42% full. */
function said(rows: number, on: number): { readonly split: string[]; readonly whole: string[] } {
  const split = wordPages(
    [
      ["Tool library", "Returns are logged at the desk.", ...drawn(rows).slice(0, on)],
      [...drawn(rows).slice(on), "Tools go back by Sunday."],
    ],
    [1, 2],
    folderOf(rows, ""),
  ).breaks.filter((s) => s.includes("kept on one page"));
  const whole = wordPages(
    [
      ["Tool library", "Returns are logged at the desk."],
      [...drawn(rows), "Tools go back by Sunday."],
    ],
    [1, 2],
    folderOf(rows, "[kept on one page]"),
    [0.42, 0.6],
  ).breaks.filter((s) => s.includes("of the way down"));
  return { split, whole };
}

describe("ao look on a table's break", () => {
  it("asks a table of four rows to keep whole, and does not ask it to split once kept whole", () => {
    const s = said(4, 2);
    expect({ split: s.split.length, whole: s.whole }).toEqual({ split: 1, whole: [] });
  });

  it("does not ask a table of seven rows to keep whole, and asks it to split once kept whole", () => {
    const s = said(7, 5);
    expect({ split: s.split, whole: s.whole.length }).toEqual({ split: [], whole: 1 });
  });
});
