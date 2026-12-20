// A line added to a free box takes the look the line beside it states for itself: in a label of centred 11 pt lines
// it is centred at 11 pt, in a card of white 16 pt words it is white at 16 pt, though the deck's text class is left,
// 18 pt and dark by the deck's habit. The habit fills only what the neighbour leaves to the chain.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914_400;
const at = (x: number, y: number, w: number, h: number): string =>
  `<a:xfrm><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>`;

/** As another tool draws them: a label of two centred lines, 12 pt bold and 11 pt, and a card of white 16 pt words. */
const LABEL = `<p:sp><p:nvSpPr><p:cNvPr id="91" name="Label 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${at(0.5, 3.5, 2, 1)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1200" b="1" dirty="0"/><a:t>Bollards painted</a:t></a:r><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1100" dirty="0"/><a:t>in 2029</a:t></a:r><a:endParaRPr lang="en-US" sz="1100" dirty="0"/></a:p></p:txBody></p:sp>`;
const white = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>';
const CARD = `<p:sp><p:nvSpPr><p:cNvPr id="92" name="Card 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${at(5, 2, 4, 2.5)}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="2E6B4F"/></a:solidFill></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1600" dirty="0">${white}</a:rPr><a:t>Towpath</a:t></a:r><a:endParaRPr lang="en-US" sz="1600" dirty="0"/></a:p><a:p><a:r><a:rPr lang="en-US" sz="1600" dirty="0">${white}</a:rPr><a:t>shingle relaid by summer</a:t></a:r><a:endParaRPr lang="en-US" sz="1600" dirty="0"/></a:p></p:txBody></p:sp>`;

/** The paragraph of slide 2's XML whose words are `words`. */
function paragraphOf(file: string, words: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:p>.*?<\/a:p>/gu)].find((m) => m[0].includes(`<a:t>${words}</a:t>`))?.[0] ?? "";
}

it("writes a line added to a free box in the look of the line beside it", async () => {
  const made = written("Tiller works.pptx", new Uint8Array());
  rmSync(made);
  expect((await ao("new", made)).exit).toBe(0);
  const theme = readFileSync(join(`${made}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(join(`${made}.ao`, "slides/01a.md"), `# slide · layout "${layout}"\ntitle: Tiller works\n`);
  // Text boxes the deck itself made on three slides: the deck's habit for its text is then 18 pt, left and dark.
  for (const n of [2, 3, 4])
    writeFileSync(
      join(`${made}.ao`, `slides/01${"abcd"[n - 1]}.md`),
      `# slide · layout "${layout}"\ntitle: Reach ${n}\ntext box · x 1.00 y 2.00 w 6.00 h 1.00: dredging of reach ${n}\n`,
    );
  expect((await ao("save", made, "--close")).exit).toBe(0);
  const bytes = partsRewritten(
    new Uint8Array(readFileSync(made)),
    (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
    (xml) => xml.replace("</p:spTree>", `${LABEL}${CARD}</p:spTree>`),
  );
  const file = written("Tiller works again.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const after = (words: string, line: string): void => {
    const i = lines.findIndex((l) => l.endsWith(` ${words}`));
    let j = i + 1;
    while (/^ {4}⚑ /u.test(lines[j] ?? "")) j += 1;
    lines.splice(j, 0, line);
  };
  after("in 2029", "  checked twice");
  after("Towpath", "  posts set at the lock");
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  expect(saved.text).not.toMatch(/not written/iu);
  const label = paragraphOf(file, "checked twice");
  const card = paragraphOf(file, "posts set at the lock");
  expect({
    centred: /<a:pPr algn="ctr"/u.test(label),
    labelSize: /<a:rPr [^>]*sz="1100"/u.test(label),
    cardSize: /<a:rPr [^>]*sz="1600"/u.test(card),
    cardWhite: card.includes('<a:srgbClr val="FFFFFF"/>'),
  }).toEqual({ centred: true, labelSize: true, cardSize: true, cardWhite: true });
});
