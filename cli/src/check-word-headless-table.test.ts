// ao check on a table of a Word file that runs over pages with its first row on the first of them alone, where the
// pages cannot be drawn: the file's own marks say it.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

interface Made {
  readonly rows?: number;
  readonly repeats?: boolean;
  readonly heads?: readonly [string, string];
  /** What each row begins with. */
  readonly named?: string;
  /** In half points. */
  readonly size?: number;
}
function dues({ rows = 70, repeats = false, heads = ["Boat", "Due"], named = heads[0] === "Boat" ? "Skiff" : "Crate", size = 22 }: Made = {}): string {
  const row = (cells: readonly string[], more = ""): string =>
    `<w:tr>${more}${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:sz w:val="${size}"/></w:rPr><w:t>${c}</w:t></w:r></w:p></w:tc>`).join("")}</w:tr>`;
  const body = Array.from({ length: rows }, (_, k) => row([`${named} ${k + (named === "Crate" ? 2 : 1)}`, `£${150 + k}`])).join("");
  return wordFile("Dues.docx", `${para("Each boat pays once a year.")}<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row(heads, repeats ? "<w:trPr><w:tblHeader/></w:trPr>" : "")}${body}</w:tbl>${para("The list hangs at the slipway.")}`);
}

async function said(now: string, was?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(was === undefined ? [] : ["--against", was])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- the table"));
}
const LINE = '- the table "Boat | Due": its 71 rows run over pages, and its first row stands on the first of them alone. Repeat its first row at the top of each page (w:tblHeader in that row\'s w:trPr).';

it("names a long table whose first row no longer stands again on its next page, and a new one", async () => {
  expect(await said(dues(), dues({ repeats: true }))).toEqual([LINE]);
  expect(await said(dues())).toEqual([LINE]);
});

it("says nothing of one that was so, that fits a page, that repeats it, or whose first row is no heading", async () => {
  expect(await said(dues({ rows: 71 }), dues())).toEqual([]);
  expect(await said(dues({ rows: 45, size: 14 }), dues({ rows: 45, size: 14, repeats: true }))).toEqual([]);
  expect(await said(dues({ repeats: true }))).toEqual([]);
  // Labels made of a list hold its words.
  const labels = { heads: ["Crate 1", "£149"] } as const;
  expect(await said(dues(labels))).toEqual([]);
  expect(await said(dues(labels), dues({ repeats: true, named: "Crate" }))).toEqual([]);
});
