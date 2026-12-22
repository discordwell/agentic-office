// A new table whose line gives no widths keeps its short cells, dates, names and amounts, on one line where the page has
// room for them, and its longer words wrap in what is left; the columns add up to the width of the text.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const PAGE =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const TEXT = 11906 - 2 * 1440;

async function widths(...rows: string[]): Promise<number[]> {
  const file = wordFile("Moorings.docx", `${para("The moorings.")}${para("Thanks.")}${PAGE}`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, inserted("The moorings.", ...rows));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return [...mainXml(file).matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => Number(m[1]));
}

it("gives a column of dates the room of its longest date beside a column of remarks", async () => {
  const [, , from = 0, remarks = 0, , since = 0, ...none] = await widths(
    "| Berth | Length | Free from | Remarks | Next in line | Waiting since |",
    "| 7 | 9 m | 11 November 2031 | One cleat is missing on the port side and the ladder is loose | Ada Quill | 14 May 2029 |",
    "| 12 | 11 m | 1 December 2031 | Good | Bo Farthing | 22 September 2029 |",
  );
  expect(none).toEqual([]);
  // "22 September 2029" at 10 or 11 pt and its cell's side margins: about 100 pt.
  expect(from).toBeGreaterThan(1850);
  expect(since).toBeGreaterThan(1850);
  expect(remarks).toBeGreaterThan(1500);
});

it("leaves two columns of long words their even shares", async () => {
  const long = "The gate is shut at dusk and opened again when the first boat calls in the morning.";
  const got = await widths("| Before | After |", `| ${long} | ${long} |`);
  expect(got.reduce((a, b) => a + b, 0)).toBe(TEXT);
  expect(Math.abs((got[0] ?? 0) - (got[1] ?? 0))).toBeLessThan(20);
});
