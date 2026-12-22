// A line moved past another in a save without tracked changes, where both hold what no new line can, a note, a picture
// or a content control: its paragraph goes to the new place as it stands, where the save refused it for its object.
// Tracked, it is refused with the way through, as Word records no move of such an object. So too a paragraph a text box
// stands on, which goes with the box where the box's own line goes along.
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { mainXml, withComments, wordFileWithNotes } from "./testing/word.ts";
import { decided, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const note = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const PICTURE =
  '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Picture 1" descr="A small pier"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const CONTROL = `<w:sdt><w:sdtPr><w:alias w:val="Size"/><w:id w:val="4711"/></w:sdtPr><w:sdtContent>${run("Long")}</w:sdtContent></w:sdt>`;
const START = '<w:commentRangeStart w:id="7"/>';
const END = '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>';

const BOX = boxRun(par(run("Mind the step")));

const FIRST = par(run("Boats leave at noon") + note(1));
const LAST = par(run("Ask the mate."));

async function sailings(...paragraphs: string[]): Promise<string> {
  const body = paragraphs.join("");
  const file = wordFileWithNotes("Sailings.docx", body, ["Not on Sundays.", "Tide allowing.", "In cash."]);
  if (body.includes("commentReference"))
    withComments(file, `<w:comment w:id="7" ${HERS} w:initials="IT">${par(run("In winter too?"))}</w:comment>`);
  await runAo(["open", file], {});
  return file;
}
const has = (words: string) => (l: string): boolean => l.includes(words);
/** The line that holds `words`, with the ↳ lines under it, put right above the one that holds `to`. */
const above = (words: string, to: string) => (lines: string[]): string[] => {
  const from = lines.findIndex(has(words));
  const under = lines.slice(from + 1).findIndex((l) => !l.trimStart().startsWith("↳"));
  const rest = lines.toSpliced(from, under + 1);
  return rest.toSpliced(rest.findIndex(has(to)), 0, ...lines.slice(from, from + under + 1));
};
/** The lines as an agent types them that wrote the text out anew, without their anchors. */
const bare = (lines: string[]): string[] => lines.map((l) => l.replace(/^\{\w+\} /u, ""));
/** The markup with its notes' ids in the order they stand in, as a save that moves one leaves them. */
const counted = (xml: string): string => {
  let id = 0;
  return xml.replace(/(<w:footnoteReference w:id=")\d+/gu, (_, tag: string) => `${tag}${++id}`);
};
const textOf = (xml: string): string[] =>
  [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map((m) => [...m[0].matchAll(/<w:t[ >][^<]*/gu)].map((t) => t[0].replace(/^[^>]*>/u, "")).join(""));

describe("a line moved past one with a note, saved without tracked changes", () => {
  it.each([
    ["a note", par(run("The tide turns at two") + note(2))],
    ["a picture", par(run("The tide turns at the pier ") + PICTURE)],
    ["a content control", par(run("The tide turns, size ") + CONTROL)],
    ["a comment and a note", par(START + run("The tide turns") + END + note(2))],
  ])("goes to its place with %s as it stands", async (_, tide) => {
    const file = await sailings(FIRST, tide, LAST);
    editBody(file, above("The tide turns", "Boats leave"));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toMatch(/body\.md line 1: moved "The tide turns.*" here from line 2/u);
    const xml = mainXml(file);
    expect(xml).toContain(counted(tide + FIRST + LAST));
    expect(bodyLines(file)[0]).toContain("The tide turns");
    expect((await runAo(["save", file], {})).text).toContain("Nothing to save");
    await runAo(["undo", file], {});
    expect(mainXml(file)).toContain(FIRST + tide + LAST);
  });

  it("takes an edit of its words along, and stands between two new lines", async () => {
    const file = await sailings(FIRST, par(run("The tide turns at two") + note(2)), LAST);
    editBody(file, (lines) => {
      const [tide = "", ...rest] = above("The tide turns", "Boats leave")(lines);
      return ["Winter hours.", tide.replace("at two", "at three"), "Bring a coat.", ...rest];
    });
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    const xml = mainXml(file);
    expect(textOf(xml)).toEqual(["Winter hours.", "The tide turns at three", "Bring a coat.", "Boats leave at noon", "Ask the mate."]);
    expect(xml).toMatch(/at three<\/w:t><\/w:r>.*w:id="1".*Boats leave at noon.*w:id="2"/su);
  });

  it("takes a new note typed on it along", async () => {
    const file = await sailings(FIRST, par(run("The tide turns at two") + note(2)), LAST);
    editBody(file, (lines) => above("Ask the mate", "Boats leave")(lines).map((l) => l.replace("Ask the mate", "Ask the mate[^9]")));
    appendFileSync(join(`${file}.ao`, "notes.md"), "\n[^9]: He is on deck.\n");
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(textOf(mainXml(file))).toEqual(["Ask the mate.", "Boats leave at noon", "The tide turns at two"]);
    expect(bodyLines(file)[0]).toMatch(/Ask the mate\[\^1\]\./u);
  });

  it.each([
    ["ends a section", par(run("The tide turns at two") + note(2)).replace("<w:p>", '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>'), LAST],
    ["holds the start of a comment that ends in the next", par(START + run("The tide turns at two") + note(2)), par(run("Ask the mate.") + END)],
  ])("is refused where it %s", async (_, tide, last) => {
    const file = await sailings(FIRST, tide, last);
    const was = readFileSync(file);
    editBody(file, above("The tide turns", "Boats leave"));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).not.toBe(0);
    expect(out.text).toContain("was moved");
    expect(readFileSync(file).equals(was)).toBe(true);
  });
});

it.each([
  ["as it is", (lines: string[]) => lines],
  ["typed again without anchors", bare],
])("a line with a note moved past another with one, %s, is refused in a tracked save, with the way through", async (_, typed) => {
  const file = await sailings(FIRST, par(run("The tide turns at two") + note(2)), LAST);
  const was = readFileSync(file);
  editBody(file, (lines) => typed(above("The tide turns", "Boats leave")(lines)));
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).not.toBe(0);
  expect(out.text).toContain("or save the move in a save without --track");
  expect(readFileSync(file).equals(was)).toBe(true);
});

describe("a paragraph a text box stands on, moved past two others", () => {
  const boxed = (more: string): string => par(run("The tide turns at two") + BOX + more);
  const [NOON, MATE] = [par(run("Boats leave at noon.")), par(run("Fares are on the board."))];
  /** The paragraph's line and the box's, put right above the last. */
  const down = (lines: string[]): string[] => {
    const goes = lines.filter((l) => l.includes("The tide turns") || l.includes("Mind the step"));
    const rest = lines.filter((l) => !goes.includes(l));
    return rest.toSpliced(rest.findIndex(has("Ask the mate")), 0, ...goes);
  };

  it.each(SAVES)("goes there with the box, whose line goes along, $how", async ({ flags }) => {
    const file = await sailings(boxed(""), NOON, MATE, LAST);
    editBody(file, down);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const now = decided(file, "accept");
    expect(textOf(now)).toEqual(["Boats leave at noon.", "Fares are on the board.", "The tide turns at twoMind the step", "Ask the mate."]);
    expect(now).toContain(BOX);
    expect(textOf(decided(file, "reject"))).toEqual(textOf(flags.length > 0 ? boxed("") + NOON + MATE + LAST : now));
  });

  it("goes there with the box and its note, without tracked changes", async () => {
    const others = FIRST + par(run("Fares are on the board") + note(3));
    const file = await sailings(boxed(note(2)), others, LAST);
    editBody(file, down);
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(mainXml(file)).toContain(counted(others + boxed(note(2)) + LAST));
  });

  it.each(SAVES)("keeps its box where the text is typed again without anchors, $how", async ({ flags }) => {
    const mate = par(run("The mate turns the key") + BOX);
    const file = await sailings(NOON, boxed(""), mate, LAST);
    editBody(file, (lines) => bare(lines).map((l) => l.replace("at noon", "at one")));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(decided(file, "accept")).toContain(boxed("") + mate + LAST);
    expect(textOf(decided(file, "accept"))[0]).toBe("Boats leave at one.");
  });
});
