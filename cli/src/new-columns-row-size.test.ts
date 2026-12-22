// Two columns put in a Word table in the save that also fills an empty cell of one of its rows: the new cells of that
// row are set in the size its other cells share, as those of the rows beside it are, where the words just typed had no
// size yet and left the new ones in the document's own. A row whose cells share no one size gives none.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (t: string, half: number): string =>
  `<w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr><w:p>${t === "" ? "" : `<w:r><w:rPr><w:sz w:val="${half}"/></w:rPr><w:t>${t}</w:t></w:r>`}</w:p></w:tc>`;
const table = (rows: readonly (readonly string[])[], half: (column: number) => number): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6400" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1600"/>'.repeat(4)}</w:tblGrid>${rows
    .map((r) => `<w:tr>${r.map((t, k) => cell(t, half(k))).join("")}</w:tr>`)
    .join("")}</w:tbl><w:p/>`;
const ROWS = [["Time", "Monday", "Tuesday", "Wednesday"], ["18:00", "Yoga", "Fiddle", ""], ["19:00", "Bridge", "Quilting", "Chess"]];
const ADDED = [["Thursday", "Friday"], ["Dancing", "Theatre"], ["Drumming", "Singing"]];

/** The size, in half points, each cell's words are set in, by their words. */
const sizes = (file: string): Map<string, string | undefined> =>
  new Map(
    [...mainXml(file).matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)].map(([r]) => [
      /<w:t[^>]*>([^<]*)</u.exec(r)?.[1] ?? "",
      /<w:sz w:val="(\d+)"/u.exec(r)?.[1],
    ]),
  );
async function widened(half: (column: number) => number): Promise<Map<string, string | undefined>> {
  const file = wordFile("Evenings.docx", table(ROWS, half));
  await runAo(["open", file], {});
  let row = 0;
  editBody(file, (ls) =>
    ls.map((l) => (/^\{\w+\} \|/u.test(l) ? `${l.replace("| Fiddle |  |", "| Fiddle | Choir |")} ${(ADDED[row++] ?? []).join(" | ")} |` : l)),
  );
  const saved = await runAo(["save", file], {});
  expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
  return sizes(file);
}

it("sets the new cells of a row in the size of its other cells, also where the save fills an empty one", async () => {
  const set = await widened(() => 18);
  expect(ADDED.flat().map((t) => [t, set.get(t)])).toEqual(ADDED.flat().map((t) => [t, "18"]));
});

it("gives none where the row's cells share no one size", async () => {
  const set = await widened((k) => 16 + 2 * k);
  expect(ADDED.flat().map((t) => set.get(t))).toEqual(ADDED.flat().map(() => undefined));
});
