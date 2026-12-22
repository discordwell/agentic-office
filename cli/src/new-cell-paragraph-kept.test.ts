// A new paragraph in a table's cell keeps with the next line where its whole row does, as the row's other cells do: in
// a new table with a cell of two paragraphs, which stays whole on its page, and in a table the document has. A tracked
// save writes the new paragraph so, with no format change of its own beside it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";
const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** Each row of the file's tables, as whether each of its paragraphs keeps with the next. */
const keeps = (file: string): boolean[][] =>
  [...mainXml(file).matchAll(/<w:tr[ >].*?<\/w:tr>/gu)].map(([row]) =>
    [...row.matchAll(/<w:p[ >].*?<\/w:p>/gu)].map(([p]) =>
      /<w:keepNext\/>/u.test(p.replace(/<w:pPrChange.*?<\/w:pPrChange>/u, "")),
    ),
  );

/** A short file with a new table whose middle row has a cell of two paragraphs, saved. */
async function made(...how: string[]): Promise<string> {
  const file = wordFile("Skiff crews.docx", para("The skiffs go out on Sundays."));
  await runAo(["open", file, ...how], {});
  editBody(file, (ls) => [
    ...ls.filter((l) => !l.includes(END)),
    "| Skiff | Rowers |",
    "| Dunlin | Two rowers ¶ One cox |",
    "| Avocet | Four rowers |",
    "| Plover | One rower |",
    ...ls.filter((l) => l.includes(END)),
  ]);
  const saved = await runAo(["save", file, ...how], {});
  expect(saved.exit, saved.text).toBe(0);
  return file;
}

describe("a new paragraph in a cell of a row kept with the next", () => {
  it("keeps with the next too, so a new table stays whole", async () => {
    const file = await made();
    expect(keeps(file)).toEqual([
      [true, true],
      [true, true, true],
      [true, true],
      [false, false],
    ]);
    expect(bodyLines(file).find((l) => l.includes("⟦table"))).toContain("kept on one page");
  });

  it("is written so in a tracked save, with no format change", async () => {
    const file = await made("--track", "--author", "Ingrid Tarn");
    expect(keeps(file)[1]).toEqual([true, true, true]);
    expect(/<w:tbl>.*<\/w:tbl>/u.exec(mainXml(file))?.[0]).not.toContain("w:pPrChange");
  });

  it("does so in a table the document has, and not in its last row", async () => {
    const file = await made();
    await runAo(["open", file, "--fresh"], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l.replace("| Four rowers |", "| Four rowers ¶ A cox |").replace("| One rower |", "| One rower ¶ No cox |"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(keeps(file).slice(2)).toEqual([
      [true, true, true],
      [false, false, false],
    ]);
    expect(bodyLines(file).find((l) => l.includes("⟦table"))).toContain("kept on one page");
  });
});
