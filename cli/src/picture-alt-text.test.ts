// A picture's alt text shows on its line, a long one's start with … at its end, and other words written there are the
// picture's: in a line's text, on a floating picture's own line, and in a table's cell.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...inner: readonly string[]): string => `<w:p>${inner.join("")}</w:p>`;
const SHAPE =
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"/></a:graphic>';
const docPr = (id: number, alt: string | null): string =>
  `<wp:docPr id="${id}" name="Picture ${id}"${alt === null ? "" : ` descr="${alt}"`}/>`;
const picture = (id: number, alt: string | null): string =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="457200"/>${docPr(id, alt)}${SHAPE}</wp:inline></w:drawing></w:r>`;
const floating = (id: number, alt: string | null): string =>
  `<w:r><w:drawing><wp:anchor behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" simplePos="0" relativeHeight="2"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="457200" cy="457200"/><wp:wrapSquare wrapText="bothSides"/>${docPr(id, alt)}${SHAPE}</wp:anchor></w:drawing></w:r>`;
const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const table = (inner: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(para(run("Shed")))}${cell(inner)}</w:tr></w:tbl>`;

const boats = (...blocks: readonly string[]): string => wordFile("Boats.docx", blocks.join(""));
/** Each alt text the file's pictures hold, in order. */
const alts = (file: string): string[] =>
  [...mainXml(file).matchAll(/<wp:docPr [^>]*?descr="([^"]*)"/gu)].map((m) => m[1] ?? "");

async function saved(file: string, from: string, to: string, ...flags: string[]): Promise<string> {
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
  const said = await runAo(["save", file, ...flags], {});
  expect(said.exit, said.text).toBe(0);
  expect(said.text).toContain("Proven unchanged");
  return said.text;
}
async function opened(...blocks: readonly string[]): Promise<string> {
  const file = boats(...blocks);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

describe("a picture's alt text in a Word file", () => {
  it("shows on the picture's line, and other words written there are saved", async () => {
    const file = await opened(
      para(picture(1, "The slipway at low tide"), run(" and "), picture(2, "shed_0915.jpg")),
      para(run("Both were taken in May.")),
    );
    expect(bodyLines(file).join("\n")).toContain(
      '⟦picture "Picture 1", alt text "The slipway at low tide"⟧ and ⟦picture "Picture 2", alt text "shed_0915.jpg"⟧',
    );
    const said = await saved(file, "shed_0915.jpg", 'The "long" shed & its doors');
    expect(said).toContain('alt text of its picture 2 of 2 now "The "long" shed & its doors"');
    expect(alts(file)).toEqual(["The slipway at low tide", "The &quot;long&quot; shed &amp; its doors"]);
    expect((await reopenedLines(file)).join("\n")).toContain(
      '⟦picture "Picture 2", alt text "The "long" shed & its doors"⟧',
    );
  });

  it("is given to a picture that has none, and taken off one that has", async () => {
    const file = await opened(para(picture(1, null)), para(picture(2, "slip_0940.jpg")));
    const said = await saved(file, "alt text absent", 'alt text "The slipway"');
    expect(said).toContain('alt text of its picture now "The slipway"');
    expect(await saved(file, 'alt text "slip_0940.jpg"', "alt text absent")).toContain(
      "alt text of its picture taken off",
    );
    expect(alts(file)).toEqual(["The slipway", ""]);
    expect((await reopenedLines(file)).filter((l) => l.includes("⟦picture"))).toEqual([
      expect.stringContaining('⟦picture "Picture 1", alt text "The slipway"⟧'),
      expect.stringContaining('⟦picture "Picture 2", alt text absent⟧'),
    ]);
  });

  it("shows a long one's start, and a … left at its end keeps the rest", async () => {
    const long = `The old slipway, ${"with a boat on each cradle, ".repeat(6)}at low tide`;
    const file = await opened(para(picture(1, long)));
    const line = bodyLines(file).find((l) => l.includes("⟦picture")) ?? "";
    const shown = /alt text "(.*)"⟧/u.exec(line)?.[1] ?? "";
    expect(shown.length).toBeLessThanOrEqual(120);
    expect(shown.endsWith("…")).toBe(true);
    expect(long.startsWith(shown.slice(0, -1))).toBe(true);
    await saved(file, "The old slipway", "The new slipway");
    expect(alts(file)).toEqual([long.replace("old", "new")]);
    await saved(file, line.slice(line.indexOf("alt text")).replace("old", "new"), 'alt text "The slipway"⟧');
    expect(alts(file)).toEqual(["The slipway"]);
  });

  it("is found by its line, and by the file's part past the words the line shows", async () => {
    const file = await opened(
      para(picture(1, "The slipway")),
      para(picture(2, `${"A boat on its cradle, ".repeat(6)}by the slipway`)),
    );
    const found = (await runAo(["find", file, "slipway"], {})).text.split("\n");
    expect(found[0]).toBe('"slipway" in Boats.docx: 2 places');
    expect(found[1]).toMatch(/^- body\.md line 1: .*alt text "The slipway"⟧$/u);
    expect(found[2]).toMatch(/^- a picture's or shape's alt text \(word\/document\.xml\): /u);
  });

  it("changes on a floating picture's own line, in the body and in a cell", async () => {
    const file = await opened(
      para(floating(1, "gate.png"), run("The gate is shut.")),
      table(para(floating(2, "shed.png"), run("Boats"))),
      para(run("Ask at the office.")),
    );
    expect(bodyLines(file).join("\n")).toContain('⟦floating picture "Picture 1" · alt text "gate.png"⟧');
    await saved(file, "gate.png", "The gate, shut");
    await saved(file, "shed.png", "The long shed");
    expect(alts(file)).toEqual(["The gate, shut", "The long shed"]);
  });

  it("is written beside other words of the line, and as it stands in a tracked save, which says so", async () => {
    const file = await opened(para(run("The shed: "), picture(1, "shed.png"), run(" in May.")));
    editBody(file, (lines) => lines.map((l) => l.replace("in May", "in June").replace("shed.png", "The shed")));
    const said = await runAo(["save", file, "--track"], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain(
      'alt text of its picture now "The shed" (not tracked: Word records no change of an alt text)',
    );
    expect(said.text).toContain("Proven unchanged");
    expect(alts(file)).toEqual(["The shed"]);
    const xml = mainXml(file);
    expect(xml).toMatch(/<w:del [^>]*>[\s\S]*May/u);
    expect(xml.match(/<w:drawing>/gu)).toHaveLength(1);
  });

  it("comes back with ao undo", async () => {
    const file = await opened(para(picture(1, "shed.png")));
    await saved(file, "shed.png", "The shed");
    const undone = await runAo(["undo", file], {});
    expect(undone.exit, undone.text).toBe(0);
    expect(alts(file)).toEqual(["shed.png"]);
  });

  it("is a line the folder of an older ao wrote without the words, which asks nothing", async () => {
    const file = await opened(para(picture(1, "shed.png")), para(run("The gate is shut.")));
    editBody(file, (lines) =>
      lines.map((l) => l.replace('alt text "shed.png"', "alt text present").replace("shut", "open")),
    );
    const said = await runAo(["save", file], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).not.toContain("alt text of its picture");
    expect(alts(file)).toEqual(["shed.png"]);
  });
});
