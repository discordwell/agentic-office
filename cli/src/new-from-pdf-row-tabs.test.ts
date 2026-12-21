// ao new <file.docx> --from <file.pdf>: a table whose words do not fall into columns, as one where a sentence runs across
// them, is written a line a row, its cells apart by tabs; each line has a tab stop at each column, so its words stand
// under one another as in the PDF, and a row with an empty cell keeps the cells after it in their own columns.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);

const ROWS = [
  ["Day", "Room", "Hours"],
  ["Monday", "Front room", "9 to 5"],
  ["Tuesday closed all day for the floor to be laid", null, null],
  ["Wednesday", null, "10 to 4"],
  ["Thursday", "Back room", "9 to 1"],
] as const;
const XS = [72, 200, 330, 460];

/** The rooms' table ruled in black, its third row's sentence across the column rules. */
function rooms(): string[] {
  const cells = ROWS.flatMap((r, k) =>
    r.flatMap((t, j) => (t === null ? [] : [words((XS[j] ?? 0) + 4, 114 + k * 20, t)])),
  );
  const across = [0, 1, 2, 3, 4, 5].map((k) => rule(72, 100 + k * 20, 460, 100 + k * 20));
  return [...cells, ...across, ...XS.map((x) => rule(x, 100, x, 200))];
}

/** Each paragraph's tab stops, in points, and its words, a tab as "|". */
const lines = (xml: string): { tabs: number[]; text: string }[] =>
  [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) => ({
    tabs: [...p.matchAll(/<w:tab w:val="left" w:pos="(\d+)"\/>/gu)].map((m) => Number(m[1]) / 20),
    text: [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:tab\/>/gu)].map((m) => m[1] ?? "|").join(""),
  }));

it("gives each row's line a tab stop at each column, and keeps a cell after an empty one in its column", async () => {
  const pdf = written(
    "Hall rooms.pdf",
    drawnPdf([[words(72, 80, "The rooms are let by the day."), ...rooms(), words(72, 230, "Ask at the office for a key.")]]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const rows = lines(mainXml(docx)).filter((l) => /day/iu.test(l.text) && !l.text.endsWith("by the day."));
  expect(rows.map((r) => r.text)).toEqual([
    "Day|Room|Hours",
    "Monday|Front room|9 to 5",
    "Tuesday closed all day for the floor to be laid",
    "Wednesday||10 to 4",
    "Thursday|Back room|9 to 1",
  ]);
  // The page's words start at 72 pt; the second column's at 204 and the third's at 334.
  for (const r of rows) {
    expect(r.tabs, r.text).toHaveLength(2);
    expect(Math.abs((r.tabs[0] ?? 0) - 132), r.text).toBeLessThanOrEqual(1);
    expect(Math.abs((r.tabs[1] ?? 0) - 262), r.text).toBeLessThanOrEqual(1);
  }
}, 120_000);
