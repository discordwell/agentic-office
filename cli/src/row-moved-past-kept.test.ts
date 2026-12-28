// A table's row lines put in another order, one of the rows with a picture, a note, a comment or a bookmark a field
// names: that row stays as it is and the rows around it move, where the save took it for the moved one, refused it for
// its picture, which it said to leave out, or wrote it anew and lost its comment.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { SAVES } from "./testing/lists.ts";
import { mainXml, withComments, wordFileWithNotes } from "./testing/word.ts";
import { decided, par, run } from "./testing/word-links.ts";

afterEach(removeCopies);

const HERS = 'w:author="Ines Tolvard" w:date="2026-11-20T09:00:00Z"';
const picture = (id: number, alt: string): string =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/><wp:docPr id="${id}" name="Picture ${id}" descr="${alt}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const row = (...cells: string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${par(c)}</w:tc>`).join("")}</w:tr>`;
const [HEAD, SKUA, GULL, AUK] = [
  row(run("Boat"), run("Hour")),
  row(run("Skua"), run("Noon")),
  row(run("Gull"), run("Dawn")),
  row(run("Auk"), run("Eight")),
];
const KEPT = {
  "a picture": row(run("Tern"), run("Dusk ") + picture(1, "A small pier")),
  "a note": row(run("Tern"), `${run("Dusk ")}<w:r><w:footnoteReference w:id="1"/></w:r>`),
  "a comment": row(
    run("Tern"),
    `<w:commentRangeStart w:id="7"/>${run("Dusk ")}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>`,
  ),
  "a bookmark a field names": row(
    run("Tern"),
    `<w:bookmarkStart w:id="9" w:name="last_boat"/>${run("Dusk ")}<w:bookmarkEnd w:id="9"/>`,
  ),
} as const;
const NAMED = `<w:p>${run("The last is at ")}<w:fldSimple w:instr=" REF last_boat ">${run("Dusk ")}</w:fldSimple></w:p>`;

async function sailings(rows: string): Promise<string> {
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
  const named = rows.includes("last_boat") ? NAMED : "";
  const file = wordFileWithNotes("Sailings.docx", par(run("Sailings")) + table + named + par(run("Ask the mate.")), [
    "Not on Sundays.",
  ]);
  if (rows.includes("commentReference"))
    withComments(file, `<w:comment w:id="7" ${HERS} w:initials="IT">${par(run("In winter too?"))}</w:comment>`);
  await runAo(["open", file], {});
  return file;
}
/** The line that holds `words` put right above the one that holds `to`, or right under it. */
const moved = (words: string, to: string, under = 0) => (lines: string[]): string[] => {
  const line = lines.find((l) => l.includes(`| ${words} |`)) ?? "";
  const rest = lines.filter((l) => l !== line);
  return rest.toSpliced(rest.findIndex((l) => l.includes(`| ${to} |`)) + under, 0, line);
};
const tableOf = (xml: string): string => /<w:tbl>.*<\/w:tbl>/su.exec(xml)?.[0] ?? "";

describe.each(SAVES)("rows in another order, saved $how", ({ how, flags }) => {
  describe.each(Object.entries(KEPT))("beside a row with %s", (_, tern) => {
    it.each([
      ["a row goes above it", moved("Gull", "Tern"), "Skua | Noon / Gull | Dawn / Tern | Dusk  / Auk | Eight"],
      ["it goes under the last", moved("Tern", "Auk", 1), "Skua | Noon / Gull | Dawn / Auk | Eight / Tern | Dusk "],
    ])("%s, and it is as it was", async (_, edit, rows) => {
      const file = await sailings(HEAD + SKUA + tern + GULL + AUK);
      const was = tableOf(mainXml(file));
      editBody(file, edit);
      const out = await runAo(["save", file, ...flags], {});
      expect(out.exit, out.text).toBe(0);
      expect(out.text).not.toMatch(/the comment "|comment #1/u);
      const now = decided(file, "accept");
      expect(flowOf(now)[1]).toBe(`[Boat | Hour / ${rows}]`);
      expect(now).toContain(tern);
      if (how === "tracked") expect(tableOf(decided(file, "reject"))).toBe(was);
    });
  });

  it("two rows with a picture each change places directly, and tracked, where no copy can hold one, the save says how", async () => {
    const gull = row(run("Gull"), run("Dawn ") + picture(2, "A buoy"));
    const file = await sailings(HEAD + SKUA + KEPT["a picture"] + gull + AUK);
    const was = readFileSync(file);
    editBody(file, moved("Gull", "Tern"));
    const out = await runAo(["save", file, ...flags], {});
    if (how !== "tracked") {
      expect(out.exit, out.text).toBe(0);
      expect(mainXml(file)).toContain(gull + KEPT["a picture"]);
      return;
    }
    expect(out.exit).toBe(1);
    expect(out.text).toMatch(/line 5: \{\w{6}\} was moved: it is now after line 4\. .*"A buoy".*put it back after line 6, or save the move in a save without --track/u);
    expect(out.text).not.toContain("write instead");
    expect(readFileSync(file).equals(was)).toBe(true);
  });
});
