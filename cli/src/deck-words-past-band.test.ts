// Words drawn on their own background band that wrap past the band's foot are told so, with what keeps them on it, and
// are never told to move off it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMU = 914_400;
/** A full-width band 1.10 in tall at the slide's top, filled and wordless. */
const band = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="backdrop"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(13.333 * EMU)}" cy="${Math.round(1.1 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="0A2A4A"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;

/** The slide's text box drawn on the band, behind it in the file, and grown with its words. */
function onBand(xml: string): string {
  const at = xml.indexOf("Arno Vaskel");
  const start = xml.lastIndexOf("<p:sp>", at);
  const end = xml.indexOf("</p:sp>", at);
  let box = xml.slice(start, end).replace(/<a:normAutofit\/>|<a:noAutofit\/>/gu, "");
  box = /<a:bodyPr[^>]*\/>/u.test(box)
    ? box.replace(/<a:bodyPr([^>]*)\/>/u, "<a:bodyPr$1><a:spAutoFit/></a:bodyPr>")
    : box.replace("</a:bodyPr>", "<a:spAutoFit/></a:bodyPr>");
  return `${xml.slice(0, start)}${band}${box}${xml.slice(end)}`;
}

it("tells words that wrap past the foot of their band so, and not to move off it", async () => {
  const file = written("crew list.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const blank = /^- "([^"]+)": no placeholders/mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/02.md"),
    `# slide · layout "${blank}"\ntext box · x 3.67 y 0.70 w 6.00 h 0.40: Arno Vaskel, Bel Tarrow, Cade Rusk\n`,
  );
  await ao("save", file);
  expect((await ao("close", file)).exit).toBe(0);
  writeFileSync(
    file,
    partsRewritten(readFileSync(file), (d) => [d.slides[1]?.part].filter((x) => x !== undefined), onBand),
  );
  expect((await ao("open", file)).exit).toBe(0);
  const words = /^\{[a-z0-9]+\} text box · .*Arno Vaskel/u;
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/^\{[a-z0-9]+\} rectangle · x 0\.00 y 0\.00 w 13\.33 h 1\.10/mu);
  edit(file, 2, words, (l) => l.replace("Cade Rusk", "Cade Rusk, Dov Hesk, Esk Varne, Wenna Olley, Arno Vaskel the younger"));
  const saved = await ao("save", file);
  const told = saved.text.split("\n").filter((l) => l.includes("text box"));
  expect({
    pastFoot: told.some((l) => /past the foot of the band .* drawn on/u.test(l)),
    keeps: told.some((l) => /taller.*fewer words.*smaller size/u.test(l)),
    moveOff: told.filter((l) => /moving it (?:down|up)|(?:down|up) \d+\.\d\d in clears it/u.test(l)),
  }).toEqual({ pastFoot: true, keeps: true, moveOff: [] });
});
