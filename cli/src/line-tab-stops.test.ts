// The tab stops a line shows are the line's stops: written on a line of a style with stops of its own, as Word's
// Footer has a centre and a right one, they stand in place of the style's, which the paragraph clears (ECMA-376
// 17.3.1.37), so the words after its tab stand where the line says. And a footer whose right stop falls short of a
// wider section's text is named by the save that makes that section, with the line that sets it there.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withStyles, wordFileWithParts, type StoryPart } from "./testing/word.ts";

afterEach(removeCopies);

/** A4 with one-inch margins: the text is 9026 twips across, 451.3 pt; turned, 13958, 697.9 pt. */
const SETUP =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const FOOTER_STYLE =
  '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:pos="9026"/></w:tabs></w:pPr></w:style>';
const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const TAB = "<w:r><w:tab/></w:r>";
/** A footer paragraph in the Footer style, its words parted by tabs, with these paragraph properties of its own. */
const footerLine = (words: readonly string[], own = ""): string =>
  `<w:p><w:pPr><w:pStyle w:val="Footer"/>${own}</w:pPr>${words.map((t) => `<w:r><w:t>${t}</w:t></w:r>`).join(TAB)}</w:p>`;

function fileWith(...footers: string[]): string {
  const parts: StoryPart[] = [
    { id: "rIdF1", file: "footer1.xml", kind: "footer", blocks: footers.join("") },
  ];
  const ref = '<w:footerReference w:type="default" r:id="rIdF1"/>';
  const file = wordFileWithParts(
    "Mooring list.docx",
    `${para("Boats lie two abreast.")}${para("Widths are in metres.")}${para("Ask before moving one.")}<w:sectPr>${ref}${SETUP}</w:sectPr>`,
    parts,
  );
  withStyles(file, FOOTER_STYLE);
  return file;
}

const hfPath = (file: string): string => `${file}.ao/header-footer.md`;
const hfLines = (file: string): string[] =>
  readFileSync(hfPath(file), "utf8")
    .split("\n")
    .filter((l) => l !== "");
function editHf(file: string, edit: (lines: string[]) => string[]): void {
  chmodSync(hfPath(file), 0o644);
  writeFileSync(hfPath(file), `${edit(hfLines(file)).join("\n")}\n`);
}

const stopsIn = (xml: string): [string, string][] =>
  [...(/<w:tabs>([\s\S]*?)<\/w:tabs>/u.exec(xml)?.[1] ?? "").matchAll(/<w:tab [^>]*>/gu)].map(
    ([t]) => [/w:pos="(\d+)"/u.exec(t)?.[1] ?? "", /w:val="(\w+)"/u.exec(t)?.[1] ?? ""],
  );
/** The stops the paragraph shows, "9026 right": its Footer style's, less those it clears, and its own. */
function shownStops(file: string, paragraph: string): string[] {
  const styles = mainXml(file, "/word/styles.xml");
  const style = /<w:style [^>]*w:styleId="Footer"[\s\S]*?<\/w:style>/u.exec(styles)?.[0] ?? "";
  const now = new Map([...stopsIn(style), ...stopsIn(paragraph.replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/u, ""))]);
  return [...now]
    .filter(([, val]) => val !== "clear")
    .sort(([a], [b]) => Number(a) - Number(b))
    .map(([pos, val]) => `${pos} ${val}`);
}
/** The footer paragraph the section's own properties name. */
function footerPara(file: string, section = 1): string {
  const sect = mainXml(file).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu)?.[section - 1] ?? "";
  const id = /<w:footerReference [^>]*r:id="(\w+)"/u.exec(sect)?.[1] ?? "none";
  const rels = mainXml(file, "/word/_rels/document.xml.rels");
  const target = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`, "u").exec(rels)?.[1] ?? "";
  return /<w:p>[\s\S]*?<\/w:p>/u.exec(mainXml(file, `/word/${target}`))?.[0] ?? "";
}

async function saved(file: string, ...flags: string[]): Promise<string> {
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

describe("a line's own tab stops", () => {
  for (const flags of [[], ["--track"]])
    it(`stand in place of its style's${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const file = fileWith(footerLine(["Mooring list", "Page 1"]));
      expect((await runAo(["open", file], {})).exit).toBe(0);
      editHf(file, (ls) => ls.map((l) => l.replace("· footer]", "· footer · tabs 451.3 pt right]")));
      await saved(file, ...flags);
      expect(shownStops(file, footerPara(file))).toEqual(["9026 right"]);
      expect(hfLines(file)[0]).toContain("· footer · tabs 451.3 pt right] Mooring list⇥Page 1");
    });

  it("leave the style's where the words hold more tabs than the line names stops", async () => {
    const file = fileWith(footerLine(["Mooring list", "Draft", "Page 1"]));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editHf(file, (ls) => ls.map((l) => l.replace("· footer]", "· footer · tabs 440 pt right]")));
    await saved(file);
    expect(shownStops(file, footerPara(file))).toContain("4513 center");
  });

  it("taken off the line give it its style's again", async () => {
    const file = fileWith(footerLine(["Mooring list", "Page 1"]));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editHf(file, (ls) => ls.map((l) => l.replace("· footer]", "· footer · tabs 440 pt right]")));
    await saved(file);
    editHf(file, (ls) => ls.map((l) => l.replace(" · tabs 440 pt right]", "]")));
    await saved(file);
    expect(shownStops(file, footerPara(file))).toEqual(["4513 center", "9026 right"]);
  });
});

/** The body's third line begun on a new landscape section, its first two left on the portrait one. */
const turned = (lines: string[]): string[] =>
  lines.flatMap((l) =>
    l.includes("Ask before moving one.")
      ? ["[A4 portrait · margins 72 pt] ⟦section break · next page⟧", l]
      : [l.replace("[A4 portrait · margins 72 pt", "[A4 landscape · margins 72 pt")],
  );

describe("a footer whose right stop falls short of a landscape section's text", () => {
  for (const flags of [[], ["--track"]])
    it(`is named with the line that sets it there${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const file = fileWith(footerLine(["Mooring list", "", "Page 1"]));
      expect((await runAo(["open", file], {})).exit).toBe(0);
      editBody(file, turned);
      const note = (await saved(file, ...flags)).split("\n").find((l) => l.includes("right tab stop"));
      expect(note).toContain(
        "header-footer.md line 1: the footer has its right tab stop at 451.3 pt, and section 2's text is 697.9 pt wide",
      );
      const way = /write (.*) in place of (.*) on section 2's line in body\.md and save, then \[(.*)\] on the line/u;
      const [, own = "", was = "", tabs = ""] = way.exec(note ?? "") ?? [];
      expect(tabs).toBe("tabs 349 pt center, 697.9 pt right");
      // What it says to write, written, does it.
      expect(bodyLines(file).find((l) => l.includes("⟦end of"))).toContain(was);
      editBody(file, (ls) => ls.map((l) => (l.includes("⟦end of") ? l.replace(was, own) : l)));
      await saved(file);
      editHf(file, (ls) =>
        ls.map((l) => l.replace("[section 2 · footer]", `[section 2 · footer · ${tabs}]`)),
      );
      expect(await saved(file)).not.toContain("right tab stop");
      expect(shownStops(file, footerPara(file, 1))).toEqual(["4513 center", "9026 right"]);
      expect(shownStops(file, footerPara(file, 2))).toEqual(["6980 center", "13958 right"]);
    });

  it("is not named where the section's text is as wide as the stop", async () => {
    const file = fileWith(footerLine(["Mooring list", "", "Page 1"]));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      turned(ls).map((l) => l.replace("A4 landscape · margins 72 pt", "A4 landscape · margins 72 pt top, 195.3 pt right, 72 pt bottom, 195.3 pt left")),
    );
    expect(await saved(file)).not.toContain("right tab stop");
  });
});
