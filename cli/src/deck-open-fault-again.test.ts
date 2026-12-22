// A fault the deck had when ao open laid it out is not called new by a later save: a chart's ⚑ that went with its
// emptied points and came back with one of them, and an overflow onto nothing, which ao open gave no ⚑, on a box a
// save only moved: it runs as far as it did, so it has no ⚑ after the save either.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A receipt's lines under a list's head, up to the next line that is not an item. */
function listed(text: string, head: string): string[] {
  const lines = text.split("\n");
  const k = lines.findIndex((l) => l.startsWith(head));
  if (k < 0) return [];
  const rest = lines.slice(k + 1);
  const end = rest.findIndex((l) => !l.startsWith("- "));
  return end < 0 ? rest : rest.slice(0, end);
}

it("does not call new a chart's axis ⚑ it had at open that came back with a point put back", async () => {
  const made = written("Velk quarry.pptx", new Uint8Array());
  rmSync(made);
  expect((await ao("new", made)).exit).toBe(0);
  const theme = readFileSync(join(`${made}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${made}.ao`, "slides/02.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Gravel bids by yard",
      "content: chart column",
      "  title: Yearly gravel bid",
      "  categories: Quoll Works · Siskin Barrow · Oast Ferry",
      '  series "Bid": 4318400 · 4244100 · 4096750',
      "",
    ].join("\n"),
  );
  expect((await ao("save", made)).exit).toBe(0);
  const file = copied(made, "Velk quarry came.pptx");
  expect((await ao("open", file)).exit).toBe(0);
  const axis = /⚑ the chart's scale/u;
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(axis);
  const series = /^ {2}series "Bid": /u;
  edit(file, 2, series, (l) => l.replace(/: [^·]+ · [^·]+ · [^·]+?( · colour|$)/u, ": (empty) · (empty) · (empty)$1"));
  await ao("save", file);
  expect(readFileSync(slidePath(file, 2), "utf8")).not.toMatch(axis);
  edit(file, 2, series, (l) => l.replace(": (empty) · (empty) · (empty)", ": (empty) · 4244100 · (empty)"));
  const back = await ao("save", file);
  expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(axis);
  expect({
    called: listed(back.text, "New ⚑ on the slides this save changed").filter((l) => axis.test(l)),
    toAnswer: back.text.includes("each new ⚑ listed above is still to answer"),
  }).toEqual({ called: [], toAnswer: false });
});

const EMU = 914_400;
const para = (words: string): string =>
  `<a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr lang="en-GB" sz="1400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${words}</a:t></a:r></a:p>`;
/** A text box x 9.00 y 3.20 w 3.60 h 0.90 in with no insets and no autofit, its two paragraphs taller than it. */
const tallBox = `<p:sp><p:nvSpPr><p:cNvPr id="970" name="Counts"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${9 * EMU}" y="${Math.round(3.2 * EMU)}"/><a:ext cx="${Math.round(3.6 * EMU)}" cy="${Math.round(0.9 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>${para("Pits at the quarry rim held 412 nests over nine nights.")}${para("Sand martins doubled on the last count at the lower pits.")}</p:txBody></p:sp>`;

it("gives no ⚑ to, and does not call new, an overflow onto nothing of a box whose words and size are as at open after a save that moves it", async () => {
  const file = written("Tump survey.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const first = slidePath(file, 1);
  writeFileSync(
    first,
    readFileSync(first, "utf8")
      .replace(/^(\{[a-z0-9]+\} title .*): *$/mu, "$1: Nest pits of the quarry rim")
      .replace(/^ *⚑ empty placeholder.*\n/gmu, ""),
  );
  await ao("save", file);
  expect((await ao("close", file)).exit).toBe(0);
  writeFileSync(
    file,
    partsRewritten(
      readFileSync(file),
      (d) => [d.slides[0]?.part].filter((x) => x !== undefined),
      (xml) => xml.replace("</p:spTree>", `${tallBox}</p:spTree>`),
    ),
  );
  expect((await ao("open", file)).exit).toBe(0);
  const box = /^\{[a-z0-9]+\} text box · x 9\.00 y 3\.20 /u;
  edit(file, 1, box, (l) => l.replace(" y 3.20 ", " y 3.30 "));
  const moved = await ao("save", file);
  expect(moved.text).toMatch(/moved to x 9\.00 y 3\.30/u);
  const overflow = /⚑ (?:overflows|may overflow)/u;
  expect(readFileSync(slidePath(file, 1), "utf8")).not.toMatch(overflow);
  expect({
    newFlag: listed(moved.text, "New ⚑ on the slides this save changed").filter((l) => overflow.test(l)),
    sinceOpen: listed(moved.text, "Faults new since ao open").filter((l) => overflow.test(l)),
  }).toEqual({ newFlag: [], sinceOpen: [] });
});
