// A form's answer box under its guidance: the box's own size is what its words had, or its style's, and never the small
// grey guidance's above it, whether the box was emptied by a save, came empty, or was emptied and filled in two saves.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, props = ""): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const size = (pt: number): string => `<w:sz w:val="${pt * 2}"/>`;
const cell = (runs: string, mark = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p>${mark === "" ? "" : `<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`}${runs}</w:p></w:tc>`;
const table = (...rows: string[][]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid>${rows[0]?.map(() => `<w:gridCol w:w="${9000 / (rows[0]?.length ?? 1)}"/>`).join("") ?? ""}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl>`;
const GUIDE = `<w:i/><w:color w:val="666666"/>${size(8)}`;
/** A box of guidance over an answer, then a table of small words, its second row the answers. */
const form = (answer: string, mark = ""): string =>
  [
    table([cell(run("Say what the pump is for.", GUIDE))], [cell(answer, mark)]),
    "<w:p/>",
    table(
      [cell(run("Item", `<w:b/>${size(8)}`)), cell(run("Kept for", `<w:b/>${size(8)}`))],
      [cell(run("Pump sheet", size(8))), cell(run("two years", size(8)))],
    ),
    "<w:p/>",
  ].join("");

const body = (file: string): string => join(`${file}.ao`, "body.md");
/** The row line that holds `was`, its anchor kept, written as `now`. */
function rewrite(file: string, was: RegExp, now: string): void {
  const text = readFileSync(body(file), "utf8");
  const next = text.replace(was, (_, anchor: string) => `${anchor} ${now}`);
  expect(next).not.toBe(text);
  writeFileSync(body(file), next);
}
async function save(file: string): Promise<string> {
  const { exit, text } = await runAo(["save", file], {});
  expect(exit, text).toBe(0);
  return text;
}
/** The size Word draws `words` in, in points: their run's, else the 11 of Normal. */
function sizeOf(file: string, words: string): number | null {
  const runs = [...mainXml(file).matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)].map((m) => m[0]);
  const r = runs.find((x) => x.includes(`>${words}</w:t>`));
  return r === undefined ? null : Number(/<w:sz w:val="(\d+)"/u.exec(r)?.[1] ?? 22) / 2;
}
const EMPTY = /^(\{\w{6}\}) \|  \|$/mu;
const opened = async (xml: string, ...flags: string[]): Promise<string> => {
  const file = wordFile("Pump form.docx", xml);
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  return file;
};

it.each([
  ["its style's size", "", 11],
  ["a size of its own", size(10), 10],
])("keeps %s when a save empties it, for the words a later save types", async (_, props, pt) => {
  const file = await opened(form(run("It drains the cellar.", props)));
  rewrite(file, /^(\{\w{6}\}) \| .*It drains the cellar\..* \|$/mu, "|  |");
  rewrite(file, /^(\{\w{6}\}) \| Pump sheet \| two years \|$/mu, "|  |  |");
  await save(file);
  rewrite(file, EMPTY, "| It fills the tank. |");
  rewrite(file, /^(\{\w{6}\}) \|  \|  \|$/mu, "| Tank sheet | one year |");
  await save(file);
  expect(sizeOf(file, "It fills the tank.")).toBe(pt);
  expect(sizeOf(file, "Tank sheet")).toBe(8);
});

it.each([
  ["no size", ""],
  ["the style's own size", size(11)],
])("gives words typed into a box that came empty, its mark stating %s, the style's size", async (_, mark) => {
  const file = await opened(form("", mark));
  expect(readFileSync(body(file), "utf8")).toContain("{Calibri 8 pt · colour 666666}");
  rewrite(file, EMPTY, "| It fills the tank. |");
  expect(await save(file)).not.toContain("as the cells around it");
  expect(sizeOf(file, "It fills the tank.")).toBe(11);
});

it.each([
  ["between a head and the box", (guide: string, box: string) => [guide, box]],
  ["under the box", (guide: string, box: string) => [box, guide]],
])("gives words typed into a box that came empty the style's size with the guidance %s", async (_, order) => {
  const file = await opened(
    table([cell(run("Use of the pump", "<w:b/>"))], ...order(cell(run("Say what the pump is for.", GUIDE)), cell("")).map((c) => [c])),
  );
  rewrite(file, EMPTY, "| It fills the tank. |");
  expect(await save(file)).not.toContain("as the cells around it");
  expect(sizeOf(file, "It fills the tank.")).toBe(11);
});

it("still gives an empty row of a table of coloured words the size of its column's", async () => {
  const blue = `<w:color w:val="1F4E79"/>${size(8)}`;
  const file = await opened(
    table(
      [cell(run("Item", "<w:b/>")), cell(run("Kept for", "<w:b/>"))],
      [cell(run("Pump sheet", blue)), cell(run("two years", blue))],
      [cell(""), cell("")],
    ),
  );
  rewrite(file, /^(\{\w{6}\}) \|  \|  \|$/mu, "| Tank sheet | one year |");
  await save(file);
  expect(sizeOf(file, "Tank sheet")).toBe(8);
});

it("still gives a cell that came empty in a table of small words their size", async () => {
  const file = await opened(
    table(
      [cell(run("Name the pump", GUIDE)), cell("")],
      [cell(run("Maker", `<w:b/>${size(8)}`)), cell(run("Colne works", size(8)))],
    ),
  );
  rewrite(file, /^(\{\w{6}\}) (?=\|.*Name the pump).*$/mu, "| [*Name the pump*]{colour 666666} | East pump |");
  expect(await save(file)).toContain("as the cells around it");
  expect(sizeOf(file, "East pump")).toBe(8);
});
