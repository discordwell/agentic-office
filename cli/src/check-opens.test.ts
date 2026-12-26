// ao check on a workbook whose notes are drawn under names nothing declares, which a save of ao puts right, or with a part
// whose XML does not read; on a deck, whose links that lead to no part are named, but not those that name none; and on a
// Word file whose picture and link lead to nothing in it. A picture whose number leads to another kind of part, as one
// copied from another deck's slide may, shows as little.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { packageParts, partBytes, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { zip } from "../../engine/service/src/core/opc/packages.fixture.ts";
import { deckBytes } from "../../engine/service/src/core/pml/deck.fixture.ts";
import { isSure } from "./check/turn-end.ts";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { packageOf, textOf } from "./testing/parts-read.ts";
import { pdfBytes } from "./testing/pdf-bytes.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const checked = async (file: string): Promise<string[]> => (await runAo(["check", file], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));

it("names notes drawn under prefixes nothing declares, which the next save of ao puts right", async () => {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-note.xlsx"), "Crates.xlsx");
  const vml = "/xl/drawings/commentsDrawing1.vml" as PartName;
  const note = '<v:shape id="_x0000_s1027" type="#_x0000_t202"><v:fill color2="#ffffe1"/></v:shape>';
  const bytes = new TextEncoder().encode(textOf(packageOf(file), vml).replace("</xml>", `${note}</xml>`));
  const r = replaceParts(packageOf(file), [{ part: vml, bytes }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  expect(await checked(file)).toContainEqual(expect.stringMatching(/^- the notes of a sheet: Excel does not open this file as it is: .*commentsDrawing1\.vml, .* Open it with ao and save it with any change, which puts that right\.$/u));
});

it("says that nothing in a workbook was checked where the XML of a part does not read, and which part", async () => {
  const file = copied(join(import.meta.dirname, "testing", "openpyxl-note.xlsx"), "Crates.xlsx");
  const doc = packageOf(file);
  const parts = packageParts(doc).map((p): [string, string | Uint8Array] => {
    const bytes = partBytes(doc, p.name);
    if (bytes?.ok !== true) throw new Error(`no ${p.name}`);
    return [p.name.slice(1), /comment\d*\.xml$/u.test(p.name) ? textOf(doc, p.name).replace(/<\/(\w+:)?comments>/u, "<a14:x/>$&") : bytes.bytes];
  });
  writeFileSync(file, zip(Object.fromEntries(parts)));
  expect(await checked(file)).toEqual([expect.stringMatching(/^- the file: nothing in it was checked, as ao does not read it: \/xl\/comments.*prefix a14 is not bound/u)]);
});

it("says of a file with two parts by one name that LibreOffice does not open it, and how python-pptx makes a picture anew", async () => {
  // Names of one length, the second then written over with the first, in both places where the archive holds it.
  const bytes = zip({ "ppt/presentation.xml": "<p/>", "ppt/media/image1.png": "one", "ppt/media/image2.png": "two" });
  const said = Buffer.from(bytes).toString("latin1").replaceAll("image2.png", "image1.png");
  const found = await checked(written("Crates.pptx", Buffer.from(said, "latin1")));
  expect(found).toEqual([
    '- the file: two of its parts are both called "ppt/media/image1.png", so LibreOffice does not open it, and nothing in it was checked. Give each part a name of its own. python-pptx keeps the old name of a part related across from another deck: add a picture anew by `slide.part.get_or_add_image_part(io.BytesIO(part.blob))`, and give a slide a layout of this deck.',
  ]);
  expect(isSure({ key: "one name twice", rank: 0 })).toBe(true);
});

it("asks nobody to mend a deck saved as Strict Open XML, a form of PowerPoint's own that ao does not read", async () => {
  expect(await checked(written("Crates.pptx", deckBytes({ slides: [{ id: 256, part: 1, shapes: "" }], strict: true })))).toEqual([
    "- the file: nothing in it was checked, as ao does not read it: the deck /ppt/presentation.xml is Strict. Open it in PowerPoint and look yourself.",
  ]);
});

it("asks nobody to write a PDF anew for having more pages than ao opens", async () => {
  const pages = ["<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 3200 >>", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>"];
  expect(await checked(written("Bundle.pdf", pdfBytes(pages)))).toEqual([
    "- the file: nothing in it was checked, as ao does not read it: it has 3200 pages, and ao opens a PDF of up to 3000 pages. Open it in a PDF reader and look yourself.",
  ]);
});

it("names a deck's link that leads to no part, and not one to the next slide, whose id is empty", async () => {
  const file = written("Crates.pptx", smallDeck("Crates", [{ layout: "Title Only", pieces: [titleOf("Crates by yard"), boxOf("Next", 3, "On to the prices")] }]));
  const slide = "/ppt/slides/slide1.xml" as PartName;
  const linked = async (id: string, action = ""): Promise<string[]> => {
    const link = `<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${id}"${action}/>`;
    const text = deckPart(file, slide).replace(/(<p:cNvPr [^>]*name="Next"[^>]*?)\/?>(?:<\/p:cNvPr>)?/u, `$1>${link}</p:cNvPr>`);
    expect(text).toContain(link);
    const r = replaceParts(packageOf(file), [{ part: slide, text }]);
    if (!r.ok) throw new Error(r.refusal.detail);
    return checked(written("Linked.pptx", savePackage(r.doc)));
  };
  expect(await linked("", ' action="ppaction://hlinkshowjump?jump=nextslide"')).toEqual([]);
  expect(await linked("rId77")).toEqual([expect.stringMatching(/^- slide 1 "Crates by yard": the link on "On to the prices" leads nowhere/u)]);
});

it("names a picture whose number is that of the slide's layout, and not one whose number is a picture's", async () => {
  const slide = "/ppt/slides/slide1.xml" as PartName;
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const file = written("Crates.pptx", smallDeck("Crates", [{ layout: "Title Only", pieces: [titleOf("Crates by yard")] }]));
  const [rels, dot] = ["/ppt/slides/_rels/slide1.xml.rels" as PartName, "/ppt/media/dot.png" as PartName];
  const layout = /Id="([^"]+)"[^>]*slideLayout"|slideLayout"[^>]*Id="([^"]+)"/u.exec(deckPart(file, rels));
  const pictured = async (id: string): Promise<string[]> => {
    const picture = `<p:pic><p:nvPicPr><p:cNvPr id="77" name="Yard" descr="The yard"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip xmlns:r="${REL}" r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="914400" y="2743200"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree>`;
    const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64");
    const doc = packageOf(file);
    const parts = packageParts(doc).map((q): [string, string | Uint8Array] => {
      const text = (): string => textOf(doc, q.name);
      if (q.name === slide) return [slide.slice(1), text().replace("</p:spTree>", picture)];
      if (q.name === rels) return [rels.slice(1), text().replace("</Relationships>", `<Relationship Id="rId77" Type="${REL}/image" Target="../media/dot.png"/></Relationships>`)];
      if (q.name === "/[Content_Types].xml") return [q.name.slice(1), text().replace(/<Default (?=[^>]*Extension="xml")/u, '<Default Extension="png" ContentType="image/png"/>$&')];
      const bytes = partBytes(doc, q.name);
      if (bytes?.ok !== true) throw new Error(`no ${q.name}`);
      return [q.name.slice(1), bytes.bytes];
    });
    return checked(written("Pictured.pptx", zip(Object.fromEntries([...parts, [dot.slice(1), new Uint8Array(PNG)]]))));
  };
  expect(await pictured(layout?.[1] ?? layout?.[2] ?? "")).toEqual([
    '- slide 1 "Crates by yard": the picture "Yard" is not in the file, so it does not show. Put it in the file, or take its frame out.',
  ]);
  expect(await pictured("rId77")).toEqual([]);
});

it("says nothing of a picture that a theme offers for fills and that openpyxl left out of the file", async () => {
  const file = written("Crates.pptx", smallDeck("Crates", [{ layout: "Title Only", pieces: [titleOf("Crates by yard")] }]));
  const theme = "/ppt/theme/theme1.xml" as PartName;
  const offered = '<a:blipFill xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><a:blip r:embed="rId77"/><a:stretch/></a:blipFill></a:bgFillStyleLst>';
  const text = deckPart(file, theme).replace(/<a:(solidFill|gradFill)(?:(?!<a:\1\b).)*<\/a:\1>\s*<\/a:bgFillStyleLst>/su, offered);
  expect(text).toContain(offered);
  const r = replaceParts(packageOf(file), [{ part: theme, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  expect(await checked(written("Offered.pptx", savePackage(r.doc)))).toEqual([]);
});

it("names a Word file's link of no address, for which Word does not open it, before a picture that is not in it", async () => {
  const RELS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const picture = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="7" name="Slipway"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="7" name="Slipway"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId77" ${RELS}/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  const link = `<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rId78" ${RELS}><w:r><w:t>the tide table</w:t></w:r></w:hyperlink></w:p>`;
  expect(await checked(wordFile("Slip.docx", para("The slip is closed.") + picture + link))).toEqual([
    expect.stringMatching(/^- "the tide table": Word does not open this file as it is: the link /u),
    '- the text: the picture "Slipway" is not in the file, so it does not show. Put it in the file, or take its frame out.',
  ]);
});
