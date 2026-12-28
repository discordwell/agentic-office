// A new row of a table is written as `read` gives a row beside it, whatever that row's shape: cells joined across
// columns, words with a look of their own, columns the row leaves out at its end or its start, further paragraphs.
import { expect, test } from "vitest";
import { change } from "./index.ts";
import { BY, changed, linesOf, named, refused, texts } from "./testing/calls.ts";
import { para, partOf, run, word } from "./testing/word.ts";

interface Cell {
  readonly text: string;
  /** A second paragraph, in bold as its mark is. */
  readonly then?: string;
  readonly span?: number;
  /** Elements of its paragraph's properties. */
  readonly props?: string;
}
const BOLD = "<w:rPr><w:b/></w:rPr>";
const second = (text: string): string => para(run(text).replace("<w:r>", `<w:r>${BOLD}`), { props: BOLD });
const cell = ({ text, then, span = 1, props = "" }: Cell): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${3000 * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ""}</w:tcPr>${para(run(text), { props })}${then === undefined ? "" : second(then)}</w:tc>`;
const row = (cells: readonly Cell[], props = ""): string =>
  `<w:tr>${props === "" ? "" : `<w:trPr>${props}</w:trPr>`}${cells.map(cell).join("")}</w:tr>`;
const RIGHT = '<w:jc w:val="right"/>';
/** A Word file with a table of these columns and rows. */
const berths = (columns: number, rows: readonly string[]): Uint8Array =>
  word(
    para(run("Berths")) +
      `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(columns)}</w:tblGrid>${rows.join("")}</w:tbl>` +
      para(run("The quay is swept in March.")),
  );
/** Each row of the body's table: its properties and its cells' spans, as the file has them. */
const shapes = (file: Uint8Array): string[] =>
  [...partOf(file).matchAll(/<w:tr\b.*?<\/w:tr>/gu)].map(([tr]) => {
    const skipped = [...tr.matchAll(/<w:grid(Before|After) w:val="(\d)"\/>/gu)].map((m) => `${m[1]} ${m[2]}`);
    const cells = [...tr.matchAll(/<w:tcPr>.*?<\/w:tcPr>/gu)].map(([pr]) => /<w:gridSpan w:val="(\d)"/u.exec(pr)?.[1] ?? "1");
    return [...skipped, cells.join(" ")].join(", ");
  });

const FILES = {
  "a cell joined across columns before one with a look of its own": berths(4, [
    row([{ text: "Berth" }, { text: "Boat" }, { text: "Keeper" }, { text: "Dues", props: RIGHT }]),
    row([{ text: "North" }, { text: "Skiff", span: 2 }, { text: "140", props: RIGHT }]),
    row([{ text: "Total", span: 3 }, { text: "140", props: RIGHT }]),
  ]),
  "a heading across it above rows in other styles": berths(2, [
    row([{ text: "Berth" }, { text: "Boat", props: '<w:pStyle w:val="Heading2"/>' }]),
    row([{ text: "North quay", span: 2, props: '<w:pStyle w:val="Heading2"/><w:jc w:val="center"/>' }]),
    row([{ text: "One" }, { text: "Skiff", props: '<w:pStyle w:val="Heading2"/>' }]),
  ]),
  "a column that some rows leave out at their end": berths(3, [
    row([{ text: "Berth" }, { text: "Boat", span: 2 }]),
    row([{ text: "North" }, { text: "Skiff" }], '<w:gridAfter w:val="1"/>'),
    row([{ text: "South" }, { text: "Gig", span: 2 }]),
  ]),
  "a column that some rows leave out at their start": berths(3, [
    row([{ text: "Berth" }, { text: "Boat" }, { text: "Dues" }]),
    row([{ text: "Skiff" }, { text: "140", props: RIGHT }], '<w:gridBefore w:val="1"/>'),
    row([{ text: "Both", span: 2 }], '<w:gridBefore w:val="1"/>'),
  ]),
  "a second paragraph in bold": berths(2, [
    row([{ text: "Berth" }, { text: "Boat" }]),
    row([{ text: "North", then: "Let" }, { text: "Skiff" }]),
    row([{ text: "South" }, { text: "Gig", then: "Sold" }]),
  ]),
};

/** A line's text without the names of a cell's further paragraphs, which are each its own. */
const shown = (text: string): string => text.replace(/\{\w+\} /gu, "");

test.each(Object.entries(FILES))("each row of a table with %s goes in again as a new row after it", async (_, file) => {
  const rows = (await linesOf(file)).filter((l) => l.text.startsWith("| "));
  expect(rows).toHaveLength(3);
  for (const [k, at] of rows.entries())
    for (const tracked of [false, true]) {
      const r = await changed(file, [{ after: at.line, text: at.text }], { tracked });
      const was = await texts(file);
      const want = rows.flatMap((l, i) => (i === k ? [l.text, l.text] : [l.text]));
      expect((await texts(r.file)).filter((t) => t.startsWith("| ")).map(shown)).toEqual(want.map(shown));
      expect(was).toHaveLength((await texts(r.file)).length - 1);
      expect(shapes(r.file)).toEqual(shapes(file).flatMap((s, i) => (i === k ? [s, s] : [s])));
    }
});

test("a new row of a width no row of its table has is refused with the one that works", async () => {
  const file = FILES["a column that some rows leave out at their end"];
  const north = await named(file, "North");
  const { refused: why } = await refused(file, [{ after: north, text: "| East | Barge | 90 | paid |" }]);
  expect(why[0]?.said).toMatch(/^This row has 4 cells and the row beside it 2: /u);
  expect((await change(file, [{ after: north, text: "| East | Barge |" }], BY)).ok).toBe(true);
});

test("a new row inside a merge down a column says what to write there", async () => {
  const joined = (kind: string, text: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge${kind}/></w:tcPr>${para(text === "" ? "" : run(text))}</w:tc>`;
  const file = berths(2, [
    `<w:tr>${joined(' w:val="restart"', "North quay")}${cell({ text: "Skiff" })}</w:tr>`,
    `<w:tr>${joined("", "")}${cell({ text: "Gig" })}</w:tr>`,
  ]);
  const top = await named(file, "Skiff");
  const { refused: why } = await refused(file, [{ after: top, text: "| North quay | Barge |" }]);
  expect(why[0]?.said).toMatch(/^Cell 1 of this row continues the vertical merge .* write ⟨merged above⟩ for it/u);
  const r = await changed(file, [{ after: top, text: "| ⟨merged above⟩ | Barge |" }]);
  expect((await texts(r.file)).slice(2, 5)).toEqual(["| North quay | Skiff |", "| ⟨merged above⟩ | Barge |", "| ⟨merged above⟩ | Gig |"]);
});

test("a new row goes behind one whose text is longer than a line of the folder", async () => {
  const file = berths(2, [
    `<w:tr>${cell({ text: "Packing" })}${cell({ text: "The goods are packed in wood and marked with the order. ".repeat(40) })}</w:tr>`,
    `<w:tr>${cell({ text: "Freight" })}${cell({ text: "Paid by the buyer." })}</w:tr>`,
  ]);
  const long = await named(file, "Packing");
  for (const tracked of [false, true]) {
    const now = await texts((await changed(file, [{ after: long, text: "| Insurance | None. |" }], { tracked })).file);
    expect(now.filter((t) => t.startsWith("|")).map((t) => t.split(" ")[1])).toEqual(["Packing", "Insurance", "Freight"]);
  }
});
