// A table's last row deleted. The keep with next that a save had put, by its own rule, on the row before it goes with
// it, and the receipt says so: left there it tied the row now last to the line after the table. A table whose line
// says it keeps, [last rows kept] or [kept on one page], keeps so with the rows it has now, its last row tied to
// nothing after it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string, keep: boolean): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text, keep ? "<w:keepNext/>" : "")}</w:tc>`;
const JARS = ["Barley", "Clover", "Fennel", "Millet", "Radish", "Vetch"];

/** A seed store's list, a header row and six jars, then a heading; `kept`: the rows, from 0, that keep with the next. */
function store(kept: readonly number[] = []): string {
  const rows = [["Seed", "Jar"], ...JARS.map((j, k) => [j, `Jar ${k + 1}`])];
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((r, k) => `<w:tr>${r.map((t) => cell(t, kept.includes(k))).join("")}</w:tr>`)
    .join("")}</w:tbl>`;
  return wordFile(
    "Seed store.docx",
    [
      para("Seeds are kept dry."),
      table,
      para("Sign-off", '<w:pStyle w:val="Heading1"/>'),
      para("Signed by the keeper."),
    ].join(""),
  );
}

/** The rows of the saved table that keep with the next, by their first cell's words. */
function keeps(file: string): string[] {
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...table.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].flatMap((m) => {
    const paras = [...m[0].matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)];
    const word = /<w:t(?: [^>]*)?>([^<]*)</u.exec(m[0])?.[1] ?? "";
    return paras.some((p) => p[0].includes("<w:keepNext")) ? [word] : [];
  });
}

const without = (word: string) => (ls: string[]) => ls.filter((l) => !l.includes(`| ${word} |`));
const below = (word: string, ...rows: string[]) => (ls: string[]) =>
  ls.flatMap((l) => (l.includes(`| ${word} |`) ? [l, ...rows] : [l]));
/** The keep words of the table's line. */
const said = (file: string): string[] =>
  (bodyLines(file).find((l) => l.includes("⟦table")) ?? "").match(
    /last rows kept|kept on one page|cells keep with next/gu,
  ) ?? [];

async function saved(file: string, edit: (ls: string[]) => string[], ...flags: string[]) {
  editBody(file, edit);
  const { exit, text } = await runAo(["save", file, ...flags], {});
  expect(exit, text).toBe(0);
  return text;
}

describe("a table whose last row goes", () => {
  it("loses the keep a save had put on the row before it, and the receipt says so", async () => {
    const file = store();
    await runAo(["open", file], {});
    await saved(file, below("Vetch", "| Teasel | Jar 7 |"));
    expect([keeps(file), said(file)]).toEqual([["Vetch"], ["last rows kept"]]);
    const text = await saved(file, without("Teasel"));
    expect([keeps(file), said(file)]).toEqual([[], []]);
    expect(text).toMatch(/- note: body\.md line 2: the table no longer keeps its last two rows together/u);
    // A row added again is kept with the one before it again.
    const again = await saved(file, below("Vetch", "| Woad | Jar 7 |"));
    expect([keeps(file), again.includes("now keeps its last two rows together")]).toEqual([
      ["Vetch"],
      true,
    ]);
  });

  it.each([
    ["last rows kept", [5], ["Millet"]],
    ["kept on one page", [0, 1, 2, 3, 4, 5], ["Seed", "Barley", "Clover", "Fennel", "Millet"]],
  ])("keeps as its line says, [%s], with the rows it has now", async (words, kept, now) => {
    const file = store(kept);
    await runAo(["open", file], {});
    expect(said(file)).toEqual([words]);
    const text = await saved(file, without("Vetch"));
    expect([keeps(file), said(file)]).toEqual([now, [words]]);
    expect(text).toContain(`[${words}]`);
  });

  it("stays with the line after it where its last row did", async () => {
    const file = store([5, 6]);
    await runAo(["open", file], {});
    await saved(file, without("Vetch"));
    expect(keeps(file)).toEqual(["Millet", "Radish"]);
  });

  it("keeps its rows as they were where the deletion is tracked", async () => {
    const file = store([5]);
    await runAo(["open", file, "--track"], {});
    await saved(file, without("Vetch"));
    expect(keeps(file)).toEqual(["Radish"]);
  });

  it("loses the keep on a tracked new row when the new row after it is taken back", async () => {
    const file = store();
    await runAo(["open", file, "--track"], {});
    await saved(file, below("Vetch", "| Woad | Jar 7 |", "| Flax | Jar 8 |"));
    expect(keeps(file)).toEqual(["Woad"]);
    await saved(file, without("Flax"));
    expect(keeps(file)).toEqual([]);
  });
});
