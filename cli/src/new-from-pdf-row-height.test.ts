// ao new <file.docx> --from <file.pdf>: a table's rows stand as high in Word as in the PDF. Word lays a row of at least a
// height out as that height and its cells' margins above and below together (LibreOffice counts the margins within the
// height), so what the file states, the two together, is the PDF's row. One page here draws three tables by hand, their
// rows 22 pt high: one with no rules, one ruled in grey and one ruled in black.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);

const ROW = 22;
const ROWS = [
  ["Tool", "Shelf", "Lent to"],
  ["Long rake", "Upper left", "the school"],
  ["Spade", "Lower left", "nobody"],
  ["Hand saw", "By the door", "the boat yard"],
];

/** The tools' table from `top`, ruled in a grey (0 black) or, with null, not at all. */
function tools(top: number, grey: number | null): string[] {
  const xs = [72, 202, 332, 462];
  const cells = ROWS.flatMap((r, k) =>
    r.map((t, j) => words((xs[j] ?? 0) + 5, top + k * ROW + 14.5, t, k === 0 ? "B 10" : "F 10")),
  );
  if (grey === null) return cells;
  const end = top + ROWS.length * ROW;
  const across = [0, 1, 2, 3, 4].map((k) => rule(72, top + k * ROW, 462, top + k * ROW, grey));
  return [...cells, ...across, ...xs.map((x) => rule(x, top, x, end, grey))];
}

/** Each table's rows as Word lays them out, in points: the least height and the cells' margins above and below. */
function rowsInWord(xml: string): number[][] {
  return [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map(([table]) => {
    const margins = /<w:tblCellMar>([\s\S]*?)<\/w:tblCellMar>/u.exec(table)?.[1] ?? "";
    const side = (name: string): number => Number(new RegExp(`<w:${name} w:w="(\\d+)"`, "u").exec(margins)?.[1] ?? 0);
    const heights = [...table.matchAll(/<w:trHeight w:val="(\d+)" w:hRule="atLeast"\/>/gu)];
    return heights.map((m) => (Number(m[1]) + side("top") + side("bottom")) / 20);
  });
}

it("each table's rows, with the margins Word adds to their height, are as high as the PDF's", async () => {
  const pdf = written(
    "tool-shed.pdf",
    drawnPdf([
      [
        words(72, 60, "What is lent from the tool shed, and where it is kept.", "F 11"),
        ...tools(90, null),
        words(72, 210, "The same list as it hangs on the door of the shed, ruled in grey.", "F 11"),
        ...tools(240, 0.75),
        words(72, 360, "And as it stands in the book, ruled in black, for the yearly count.", "F 11"),
        ...tools(390, 0),
        words(72, 510, "Whoever takes a tool writes their name in the book by the door.", "F 11"),
      ],
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const rows = rowsInWord(mainXml(docx));
  expect(rows.map((r) => r.length)).toEqual([4, 4, 4]);
  for (const h of rows.flat()) expect(Math.abs(h - ROW), JSON.stringify(rows)).toBeLessThanOrEqual(0.5);
}, 120_000);
