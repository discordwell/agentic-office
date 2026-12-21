// The clean look, the copy of a Word file that ao look has LibreOffice draw, reads as the file does once its pending
// changes are accepted. Accept takes away a comment whose reference a deletion holds, as Word does, so the copy holds
// none: LibreOffice reads such a comment's whole range as deleted, and would leave out a kept word the range takes in.
// Every comment Accept keeps stays, and every word of the file stays for LibreOffice to show or hide.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml, withComments, wordFileWithNotes } from "./testing/word.ts";
import { wordLook } from "@agentic-office/service/print";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const HIS = 'w:author="Osric Quenby" w:date="2026-11-24T10:00:00Z"';
const start = (id: number): string => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id: number): string => `<w:commentRangeEnd w:id="${id}"/>`;
const ref = (id: number): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const del = (id: number, t: string, inside = ""): string =>
  `<w:del w:id="${id}" ${HIS}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r>${inside}</w:del>`;
const cell = (body: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${body}</w:tc>`;

const BODY = [
  // 1: Word's own form, the range from a kept word, its end and reference inside the deletion: Accept takes it.
  p(
    r("Boats moor in the east "),
    start(1),
    r("dock."),
    del(11, " Guests use the slipway.", `${end(1)}${ref(1)}`),
  ),
  // 2: the range from a kept word, its end and reference after the deletion: Accept keeps it.
  p(
    r("Fuel is sold at the "),
    start(2),
    r("quay"),
    del(12, " and the pier"),
    end(2),
    ref(2),
    r("."),
  ),
  // 3: a comment on kept words beside a deletion: Accept keeps it.
  p(start(3), r("Keys hang in the hut."), end(3), ref(3), del(13, " Ask the warden.")),
  // 4: Word's own form in a table cell: Accept takes it.
  `<w:tbl><w:tblPr><w:tblW w:w="4500" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(
    p(r("Moor "), start(4), r("bow"), del(14, " or stern", `${end(4)}${ref(4)}`), r(" first.")),
  )}</w:tr></w:tbl>`,
  p(r("Tides are posted."), '<w:r><w:footnoteReference w:id="1"/></w:r>'),
].join("");
// 5: Word's own form in a footnote: Accept takes it. The note's text closes the template's run to hold the marks.
const NOTE = `See the board</w:t></w:r>${start(5)}${r(" weekly")}${del(15, " and daily", `${end(5)}${ref(5)}`)}<w:r><w:t xml:space="preserve">.`;
const COMMENTS = [1, 2, 3, 4, 5]
  .map(
    (k) => `<w:comment w:id="${k}" ${HIS} w:initials="OQ"><w:p>${r(`Note ${k}`)}</w:p></w:comment>`,
  )
  .join("");

const refs = (xml: string): string[] =>
  [
    ...xml.matchAll(/<w:commentRangeStart w:id="(\d+)"\/>|<w:commentReference w:id="(\d+)"\/>/gu),
  ].map((m) => m[1] ?? m[2] ?? "");
const words = (xml: string): string =>
  [...xml.matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)<\/w:(?:t|delText)>/gu)]
    .map((m) => m[1])
    .join("|");

it("holds the comments Accept keeps, none it takes away, and every word of the file", () => {
  const file = wordFileWithNotes("Dock rules.docx", BODY, [NOTE]);
  withComments(file, COMMENTS);
  const look = wordLook(new Uint8Array(readFileSync(file)), "clean");
  if (typeof look === "string") throw new Error(look);
  const clean = written("Dock rules, clean.docx", look);
  const notes = "/word/footnotes.xml";
  expect({
    body: refs(mainXml(clean)),
    notes: refs(mainXml(clean, notes)),
    words: [words(mainXml(clean)), words(mainXml(clean, notes))],
  }).toEqual({
    body: ["2", "2", "3", "3"],
    notes: [],
    words: [words(mainXml(file)), words(mainXml(file, notes))],
  });
});
