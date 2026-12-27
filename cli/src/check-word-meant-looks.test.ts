// ao check on looks that somebody chose: a new heading that shows as the others of its style do, a new table all in one
// size, a text set half a point smaller to keep its pages, and headings made larger and nothing else. The same looks beside others that do not fit them are
// still named.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { editStyles, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const style = (id: string, face: string, size: number, more = ""): string =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${more}<w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:sz w:val="${size * 2}"/></w:rPr></w:style>`;
/** A Word file whose text is in the style Terms, `size` points, with headings in the style Part. */
function rules(body: string, size = 11): string {
  const file = wordFile("Rules.docx", body);
  withStyles(file, style("Terms", "Calibri", size) + style("Part", "Cambria", 17, '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>') + style("Aside", "Calibri", 11));
  return file;
}
const part = (words: string): string => para(words, "Part");
const terms = (words: string): string => para(words, "Terms");
const sized = (words: string, size: number, id = "Terms"): string =>
  `<w:p><w:pPr><w:pStyle w:val="${id}"/></w:pPr><w:r><w:rPr><w:sz w:val="${size * 2}"/></w:rPr><w:t>${words}</w:t></w:r></w:p>`;
const table = (rows: readonly (readonly string[])[], size: (row: number) => number): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
    .map((cells, k) => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${sized(c, size(k))}</w:tc>`).join("")}</w:tr>`)
    .join("")}</w:tbl>`;

const GATE = terms("The gate is locked at dusk, and the key hangs in the porch of the mill.");
const PUMP = terms("The pump is shared by both plots, and the one who breaks it mends it.");
const OLD = part("Gates") + GATE + part("Water") + PUMP;

it("says nothing of a new heading that shows as the others of its style do, whatever level it is given, and names one in a look of its own", async () => {
  const heading = (words: string, look = ""): string => `<w:p><w:pPr><w:pStyle w:val="Part"/><w:outlineLvl w:val="9"/></w:pPr><w:r>${look}<w:t>${words}</w:t></w:r></w:p>`;
  expect(await findings(rules(OLD + heading("Dogs")), rules(OLD))).toEqual([]);
  expect(await findings(rules(OLD + heading("Dogs", '<w:rPr><w:sz w:val="52"/></w:rPr>')), rules(OLD))).toEqual([expect.stringContaining('a new paragraph shows in Cambria 26, where the document\'s others show in Calibri 11: "Dogs"')]);
});

it("says nothing of a new line in bold and much larger than the text, and names one a little larger or in another face", async () => {
  const loud = (size: number, face = "Calibri"): string => `<w:p><w:pPr><w:pStyle w:val="Terms"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${face}" w:hAnsi="${face}"/><w:b/><w:sz w:val="${size * 2}"/></w:rPr><w:t>Book by 1 May!</w:t></w:r></w:p>`;
  expect(await findings(rules(OLD + loud(18)), rules(OLD))).toEqual([]);
  for (const line of [loud(12), loud(18, "Arial")]) expect(await findings(rules(OLD + line), rules(OLD))).toEqual([expect.stringContaining("a new paragraph shows in")]);
});

it("says nothing of a new table all in one size, and names one whose rows differ", async () => {
  const [rents, tolls] = [[["Plot", "Rent"], ["North", "240"]], [["Cart", "Toll"], ["Two wheels", "3"], ["Four wheels", "5"]]] as const;
  const old = OLD + table(rents, () => 11);
  expect(await findings(rules(old + GATE.replace("gate", "yard") + table(tolls, () => 9.5)), rules(old))).toEqual([]);
  expect(await findings(rules(old + GATE.replace("gate", "yard") + table(tolls, (k) => (k === 0 ? 16 : 11))), rules(old))).toEqual([
    expect.stringContaining('2 new paragraphs show in Calibri 16, where the document\'s other table cells show in Calibri 11: "Cart", "Toll"'),
  ]);
});

it("says nothing of a heading set by hand in a table's cell as the file's other headings are, and names one in a look that they have not", async () => {
  const bare = (words: string, size: number): string => `<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="${size * 2}"/></w:rPr><w:t>${words}</w:t></w:r></w:p>`;
  const form = (...rows: readonly string[]): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>${rows.map((p) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${p}</w:tc></w:tr>`).join("")}</w:tbl>`;
  const text = ["Gates", "Water", "Dogs"].map((h) => bare(h, 17) + GATE + PUMP).join("");
  const plot = [bare("Plot: North", 11), bare("Rent: 240", 11)];
  const now = (size: number): string => rules(text + form(...plot, bare("Who keeps the key", size), bare("Name: Tove Berg", 11)));
  expect(await findings(now(17), rules(text + form(...plot)))).toEqual([]);
  expect(await findings(now(20), rules(text + form(...plot)))).toEqual([
    expect.stringContaining('a new paragraph shows in Calibri 20, where the document\'s other table cells show in Calibri 11: "Who keeps the key"'),
  ]);
});

it("says nothing of a text set half a point smaller throughout, and names the style where some of the text stayed as it was", async () => {
  expect(await findings(rules(OLD + terms("Dogs stay on the lead."), 10.5), rules(OLD))).toEqual([]);
  const beside = OLD + para("Ladders are kept in the barn, under the loft.", "Aside");
  expect(await findings(rules(beside, 10.5), rules(beside))).toEqual([expect.stringContaining('the style "Terms" (Calibri 11 before, Calibri 10.5 now): 2 paragraphs nobody wrote anew look otherwise than before')]);
});

it("says nothing of headings, or of the text beside them, made larger where nothing else changed, and names the style where words did", async () => {
  const larger = (body: string, id: string): string => {
    const file = rules(body);
    editStyles(file, (xml) => xml.replace(new RegExp(`(w:styleId="${id}".*?<w:sz w:val=")(\\d+)`, "u"), (_, head: string, size: string) => `${head}${Number(size) + 6}`));
    return file;
  };
  expect(await findings(larger(OLD, "Part"), rules(OLD))).toEqual([]);
  expect(await findings(larger(OLD, "Terms"), rules(OLD))).toEqual([]);
  expect(await findings(larger(OLD + terms("Dogs stay on the lead."), "Part"), rules(OLD))).toEqual([expect.stringContaining('the style "Part" (Cambria 17 before, Cambria 20 now): 2 paragraphs nobody wrote anew look otherwise than before')]);
});

it("says nothing of a style of tables alone made smaller or larger throughout, and names it where some of a table stayed as it was or its typeface changed", async () => {
  const cells = (rows: readonly (readonly string[])[], stays = 0): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows
      .map((row, k) => `<w:tr>${row.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${k < stays ? sized(c, 9.5, "Cells") : para(c, "Cells")}</w:tc>`).join("")}</w:tr>`)
      .join("")}</w:tbl>`;
  const rents = [["Plot", "Rent"], ["North", "240"], ["South", "310"]];
  const file = (size: number, face = "Calibri", stays = 0, more: readonly string[][] = []): string => {
    const at = rules(OLD + cells([...rents, ...more], stays));
    withStyles(at, style("Cells", face, size));
    return at;
  };
  const weir = [["Weir", "185"]];
  // With the weir there are three, and the text says "both plots".
  const both = expect.stringContaining("it counts 2, and there are 3 since this work");
  for (const size of [8, 11.5]) expect(await findings(file(size, "Calibri", 0, weir), file(9.5))).toEqual([both]);
  expect(await findings(file(8, "Calibri", 1, weir), file(9.5))).toEqual([both, expect.stringContaining('the style "Cells" (Calibri 9.5 before, Calibri 8 now): 4 paragraphs')]);
  expect(await findings(file(8, "Georgia", 0, weir), file(9.5))).toEqual([both, expect.stringContaining('the style "Cells" (Calibri 9.5 before, Georgia 8 now): 6 paragraphs')]);
});

it("says nothing of a caption, a note or a line in italics set smaller than the text, and names a plain line so and a note in another typeface", async () => {
  const line = (words: string, look = '<w:sz w:val="18"/>'): string => `<w:p><w:pPr><w:pStyle w:val="Terms"/></w:pPr><w:r><w:rPr>${look}</w:rPr><w:t>${words}</w:t></w:r></w:p>`;
  for (const words of ["Table 1. Plots and rents", "Figur 2: Plots", "Note: the figures leave out the weir.", "* Let by the year.", "Source: the gatekeeper's book"])
    expect(await findings(rules(OLD + line(words)), rules(OLD))).toEqual([]);
  expect(await findings(rules(OLD + line("The figures leave out the weir.", '<w:i/><w:sz w:val="18"/>')), rules(OLD))).toEqual([]);
  const named = (is: string): unknown[] => [expect.stringContaining(`a new paragraph shows in ${is}, where the document's others show in Calibri 11`)];
  expect(await findings(rules(OLD + line("The weir is shut in winter.")), rules(OLD))).toEqual(named("Calibri 9"));
  expect(await findings(rules(OLD + line("Note: the weir is shut.", '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="18"/>')), rules(OLD))).toEqual(named("Georgia 9"));
});

it("says nothing of a caption that shows as the file's own style for captions does, and names one whose style leaves it the look of no text there", async () => {
  const georgia = (words: string): string => `<w:p><w:pPr><w:pStyle w:val="Terms"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr><w:t>${words}</w:t></w:r></w:p>`;
  const captioned = (look: string, line = "", text = OLD): string => {
    const file = rules(text + line);
    withStyles(file, `<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:rPr>${look}<w:sz w:val="24"/></w:rPr></w:style>`);
    return file;
  };
  const [line, face] = [para("Table 1. Plots and rents", "Caption"), '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>'];
  expect(await findings(captioned(face, line), captioned(face))).toEqual([]);
  const text = georgia("The gate is locked at dusk.") + georgia("The pump is shared by both plots.");
  expect(await findings(captioned("", line, text), captioned("", "", text))).toEqual([
    expect.stringMatching(/a new paragraph shows in .* 12, where the document's others show in Georgia 11: "Table 1\. Plots and rents"/u),
  ]);
});

it("says nothing of a small note in one of the two typefaces that the text shows", async () => {
  const cambria = (words: string, size: number): string => `<w:p><w:pPr><w:pStyle w:val="Terms"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Cambria" w:hAnsi="Cambria"/><w:sz w:val="${size * 2}"/></w:rPr><w:t>${words}</w:t></w:r></w:p>`;
  const old = OLD + cambria("The weir is shut from the first frost to the end of March.", 11) + PUMP.replace("pump", "winch");
  expect(await findings(rules(old + cambria("Source: the book of the gatekeeper", 9)), rules(old))).toEqual([]);
});
