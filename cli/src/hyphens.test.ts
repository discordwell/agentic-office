// A non-breaking hyphen (U+2011) and a soft hyphen (U+00AD) are Word's own elements, w:noBreakHyphen and w:softHyphen:
// a save writes each one a line types as its element, in a body line, a table cell, a footer and a comment, and the
// folder shows each element as its character, so a save that leaves those words as they are changes neither form.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const NB = "\u2011";
const SOFT = "\u00ad";
const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string): string => `<w:p>${r(text)}</w:p>`;
/** A run of `a`, Word's non-breaking hyphen, then `b`. */
const joined = (a: string, b: string): string =>
  `<w:r><w:t xml:space="preserve">${a}</w:t><w:noBreakHyphen/><w:t xml:space="preserve">${b}</w:t></w:r>`;
const cell = (body: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${body}</w:tc>`;
const SECTION =
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

/**
 * Ferry notes: a line with Word's non-breaking hyphen and a comment that holds one, a line with the character typed,
 * a timetable and a footer.
 */
function ferryNotes(footer: string): string {
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(p("Stop"))}${cell(p("Time"))}</w:tr><w:tr>${cell(`<w:p>${joined("North", "quay")}</w:p>`)}${cell(p("09:00"))}</w:tr></w:tbl>`;
  const file = wordFileWithParts(
    "Ferry notes.docx",
    [
      `<w:p>${r("The ferry to ")}${joined("Saint", "Malo leaves at ")}<w:commentRangeStart w:id="5"/>${r("nine")}<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>${r(".")}</w:p>`,
      p("Tickets are sold on board."),
      p(`Boats call at Port${NB}Vendres.`),
      table,
      SECTION,
    ].join(""),
    [{ id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks: `<w:p>${footer}</w:p>` }],
  );
  withComments(
    file,
    `<w:comment w:id="5" w:author="Tamsyn Roskear" w:date="2026-11-20T09:00:00Z" w:initials="TR"><w:p>${joined("Check", "in desk.")}</w:p></w:comment>`,
  );
  return file;
}

const FOOTER = "/word/footer1.xml";
const count = (xml: string, what: string): number => xml.split(what).length - 1;
const hf = (file: string): string => join(`${file}.ao`, "header-footer.md");

describe("a non-breaking or soft hyphen", () => {
  it("typed in a body line, a new row, a footer and a comment is written as Word's own element", async () => {
    const file = ferryNotes(r("Boatlist 2"));
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        l.endsWith("Tickets are sold on board.")
          ? [
              l.replace("on board.", `on board, cash${NB}free, in ${SOFT}advance.`),
              `  ↳ comment on "board": Ask about the day${NB}return fare.`,
            ]
          : l.includes("| North")
            ? [l, `| Light${NB}house point | 09:40 |`]
            : [l],
      ),
    );
    chmodSync(hf(file), 0o644);
    writeFileSync(
      hf(file),
      readFileSync(hf(file), "utf8").replace("Boatlist 2", `Boat${NB}list 2`),
    );
    const saved = await runAo(["save", file], {});
    const body = mainXml(file);
    const comments = mainXml(file, "/word/comments.xml");
    const footer = mainXml(file, FOOTER);
    expect({
      exit: saved.exit,
      body: [count(body, "<w:noBreakHyphen/>"), count(body, "<w:softHyphen/>")],
      comments: count(comments, "<w:noBreakHyphen/>"),
      footer: count(footer, "<w:noBreakHyphen/>"),
      characters: [body, comments, footer].some(
        (x) => x.includes(SOFT) || /‑(?![^<]*Vendres)/u.test(x),
      ),
    }).toEqual({ exit: 0, body: [4, 1], comments: 2, footer: 1, characters: false });
  });

  it("is shown as its character wherever the file holds Word's element, and a save that leaves its words keeps either form", async () => {
    const file = ferryNotes(`${joined("Boat", "list 2")}<w:r><w:softHyphen/><w:t>x</w:t></w:r>`);
    await runAo(["open", file], {});
    const lines = bodyLines(file);
    const shown = {
      body: lines.some((l) => l.endsWith(`The ferry to Saint${NB}Malo leaves at nine.`)),
      cell: lines.some((l) => l.includes(`| North${NB}quay |`)),
      comment: lines.some((l) => l.includes(`Check${NB}in desk.`)),
      footer: readFileSync(hf(file), "utf8").includes(`Boat${NB}list 2${SOFT}x`),
    };
    const before = [mainXml(file), mainXml(file, FOOTER), mainXml(file, "/word/comments.xml")];
    editBody(file, (ls) => ls.map((l) => l.replace("sold on board.", "sold at the kiosk.")));
    const saved = await runAo(["save", file], {});
    const after = [mainXml(file), mainXml(file, FOOTER), mainXml(file, "/word/comments.xml")];
    expect({
      shown,
      exit: saved.exit,
      elements: after.map((x) => count(x, "<w:noBreakHyphen/>") + count(x, "<w:softHyphen/>")),
      typed: count(after[0] ?? "", `Port${NB}Vendres`),
    }).toEqual({
      shown: { body: true, cell: true, comment: true, footer: true },
      exit: 0,
      elements: before.map((x) => count(x, "<w:noBreakHyphen/>") + count(x, "<w:softHyphen/>")),
      typed: 1,
    });
  });
});
