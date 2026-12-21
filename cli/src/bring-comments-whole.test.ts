// ao bring loses no comment of a copy: one with no paragraph id, as some writers leave it out, a reply to such a one or
// listed before what it answers, one on a point, in a cell, a new row, a footnote or a paragraph the copy changed
// without tracking. One that has no place in the file is named whole, with where it stands.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { ex, withCommentLink, withThreads } from "./testing/threads.ts";
import { mainXml, withComments, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const DAY = "2026-11-20T08:00:00Z";
const ISOLDE = `w:author="Isolde Varnham" w:date="${DAY}"`;
const TOBIN = `w:author="Tobin Oakhurst" w:date="${DAY}"`;

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const ref = (id: number): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const on = (ids: readonly number[], t: string): string =>
  ids.map((id) => `<w:commentRangeStart w:id="${id}"/>`).join("") +
  r(t) +
  ids.map((id) => `<w:commentRangeEnd w:id="${id}"/>${ref(id)}`).join("");
const said = (id: number, who: string, t: string, para?: string): string =>
  `<w:comment w:id="${id}" ${who}><w:p${para === undefined ? "" : ` w14:paraId="${para}"`}>${r(t)}</w:p></w:comment>`;
const cell = (blocks: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${blocks}</w:tc>`;
const table = (rows: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`;

const MEET = "The committee answers to the members at the ";
const LOST = "Lost property goes to the office by the slipway door.";
const file = (blocks = p(r(`${MEET}spring meeting.`)) + p(r(LOST))): string =>
  wordFile("Rules.docx", blocks);
const copy = (blocks: string, comments: string, header?: string): string => {
  const f = wordFile("Rules (copy).docx", blocks, header);
  withComments(f, comments);
  return f;
};
const marks = (f: string, name?: string): string[] =>
  (name === undefined ? bodyLines(f) : readFileSync(join(`${f}.ao`, name), "utf8").split("\n"))
    .filter((l) => l.includes("↳"))
    .map((l) => l.trim());
const part = (f: string, name: string): string => mainXml(f, `/word/${name}`);

describe("ao bring, every comment of a copy", () => {
  it("brings comments with no paragraph id: on words, on a point, in a cell, two authors on one range", async () => {
    const cells = (second: string): string =>
      table(`<w:tr>${cell(p(r("Oars")))}${cell(p(second))}</w:tr>`);
    const f = file(p(r(`${MEET}spring meeting.`)) + p(r(LOST)) + cells(r("North wall")) + p());
    const c = copy(
      p(r(MEET), on([1, 2], "spring meeting"), r(".")) +
        p(r("Lost property"), ref(3), r(" goes to the office by the slipway door.")) +
        cells(r("North ") + on([4], "wall")) +
        p(),
      said(1, ISOLDE, "Is it still in May?") +
        said(2, TOBIN, "It moved to June.") +
        said(3, TOBIN, "Boats too?") +
        said(4, ISOLDE, "Which rack?"),
    );
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).not.toContain("not brought");
    expect(marks(f)).toEqual([
      '↳ comment #1 by Isolde Varnham on "spring meeting": Is it still in May?',
      '↳ comment #2 by Tobin Oakhurst on "spring meeting": It moved to June.',
      expect.stringMatching(/^↳ comment #3 by Tobin Oakhurst\b.*: Boats too\?$/u),
      '↳ comment #4 by Isolde Varnham on "wall": Which rack?',
    ]);
  });

  it("threads a reply to the file's own comment with no id, and sets the done flag the copy set on it", async () => {
    const own = (id: number[]): string => p(r(MEET), on(id, "spring meeting"), r("."));
    const f = copy(own([1]) + p(r(LOST)), said(1, ISOLDE, "Is it still in May?"));
    const c = copy(
      own([1, 2]) + p(r(LOST)),
      said(1, ISOLDE, "Is it still in May?", "0A0B0C01") +
        said(2, TOBIN, "It moved to June.", "0A0B0C02"),
    );
    withThreads(c, ex("0A0B0C01", true) + ex("0A0B0C02", true, "0A0B0C01"));
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(marks(f)).toEqual([
      '↳ resolved #1 by Isolde Varnham on "spring meeting": Is it still in May?',
      "↳ reply #1 by Tobin Oakhurst: It moved to June.",
    ]);
  });

  it("brings a reply the copy lists before the comment it answers", async () => {
    const f = file();
    const c = copy(
      p(r(MEET), on([2, 1], "spring meeting"), r(".")) + p(r(LOST)),
      said(2, TOBIN, "It moved to June.", "0A0B0C02") +
        said(1, ISOLDE, "Is it still in May?", "0A0B0C01"),
    );
    withThreads(c, ex("0A0B0C02", false, "0A0B0C01") + ex("0A0B0C01", false));
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(marks(f)).toContain("↳ reply #1 by Tobin Oakhurst: It moved to June.");
    const listed = part(f, "comments.xml");
    expect(listed.indexOf("It moved to June.")).toBeGreaterThan(
      listed.indexOf("Is it still in May?"),
    );
  });

  it("brings both of two comments one author wrote alike in one minute", async () => {
    const f = file();
    const c = copy(
      p(r(MEET), on([1], "spring meeting"), r(".")) +
        p(r("Lost property goes to the "), on([2], "office"), r(" by the slipway door.")),
      said(1, ISOLDE, "Check this.", "0A0B0C01") + said(2, ISOLDE, "Check this.", "0A0B0C02"),
    );
    const first = copy(
      p(r(MEET), on([1], "spring meeting"), r(".")) + p(r(LOST)),
      said(1, ISOLDE, "Check this.", "0A0B0C01"),
    );
    expect((await runAo(["bring", f, first], {})).exit).toBe(0);
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(marks(f)).toEqual([
      '↳ comment #1 by Isolde Varnham on "spring meeting": Check this.',
      '↳ comment #2 by Isolde Varnham on "office": Check this.',
    ]);
  });

  it("brings a comment in a footnote, into the footnote", async () => {
    const body = p(r(LOST), '<w:r><w:footnoteReference w:id="1"/></w:r>');
    const f = wordFileWithNotes("Rules.docx", body, ["Open on weekdays."]);
    const c = wordFileWithNotes("Rules (copy).docx", body, [
      `Open on </w:t></w:r>${on([1], "weekdays")}<w:r><w:t>.`,
    ]);
    withComments(c, said(1, TOBIN, "And at weekends?"));
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain("Tobin Oakhurst 0 changes, 1 comment");
    expect(marks(f, "notes.md")).toEqual([
      '↳ comment #1 by Tobin Oakhurst on "weekdays": And at weekends?',
    ]);
  });

  it("brings a comment in a row the copy inserts, with the row", async () => {
    const row = `<w:tr>${cell(p(r("Oars")))}${cell(p(r("North wall")))}</w:tr>`;
    const ins = (id: number, t: string): string => `<w:ins w:id="${id}" ${TOBIN}>${r(t)}</w:ins>`;
    const added = `<w:tr><w:trPr><w:ins w:id="20" ${TOBIN}/></w:trPr>${cell(p(ins(21, "Boathooks")))}${cell(
      p('<w:commentRangeStart w:id="1"/>', ins(22, "Slipway"), '<w:commentRangeEnd w:id="1"/>', ref(1)),
    )}</w:tr>`;
    const f = file(p(r(LOST)) + table(row) + p());
    const c = copy(p(r(LOST)) + table(row + added) + p(), said(1, TOBIN, "Or the shed?"));
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(marks(f)).toContain('↳ comment #1 by Tobin Oakhurst on "Slipway": Or the shed?');
  });

  it("brings a comment of a paragraph the copy changed without tracking, on the words the file has, and says other words", async () => {
    const f = file();
    const c = copy(
      p(r("The committee reports to the members at the "), on([1], "spring meeting"), r(".")) +
        p(r("Lost property goes to the "), on([2], "clubhouse"), r(" by the slipway door.")),
      said(1, ISOLDE, "Is it still in May?") + said(2, ISOLDE, "It has moved."),
    );
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(marks(f)).toEqual([
      '↳ comment #1 by Isolde Varnham on "spring meeting": Is it still in May?',
      '↳ comment #2 by Isolde Varnham on "office": It has moved.',
    ]);
    expect(out.text).toContain(
      `Isolde Varnham's comment "It has moved." (Rules (copy).docx) stood on "clubhouse", which the file does not have there: brought on "office" in`,
    );
  });

  it("names a comment in a header, and one of a paragraph only the copy has, whole and with where they stand", async () => {
    const long =
      "This line says who may borrow a boat out of season, whom they ask, and what they sign before they take it out.";
    const f = file();
    const c = copy(
      p(r(`${MEET}spring meeting.`)) + p(r(LOST)) + p(on([2], "Boats are lent in winter.")),
      said(1, ISOLDE, "Add the year.") + said(2, TOBIN, long),
      p(on([1], "Club rules")),
    );
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toMatch(
      /Isolde Varnham's comment "Add the year\." \(Rules \(copy\)\.docx\) stands in header1\.xml, a header or footer, .*not brought/u,
    );
    expect(out.text).toContain(
      `Tobin Oakhurst's comment "${long}" (Rules (copy).docx) stands in a paragraph that only that copy has: not brought`,
    );
  });

  it("brings a comment's link with its address", async () => {
    const f = file();
    const c = copy(
      p(r(MEET), on([1], "spring meeting"), r(".")) + p(r(LOST)),
      `<w:comment w:id="1" ${ISOLDE}><w:p>${r("See ")}<w:hyperlink r:id="rIdPage"><w:r><w:t>the notice</w:t></w:r></w:hyperlink></w:p></w:comment>`,
    );
    withCommentLink(c, "rIdPage", "https://clubhouse.example/notice");
    const out = await runAo(["bring", f, c], {});
    expect(out.exit, out.text).toBe(0);
    const id = /<w:hyperlink r:id="([^"]+)"/u.exec(part(f, "comments.xml"))?.[1] ?? "none";
    expect(part(f, "_rels/comments.xml.rels")).toMatch(
      new RegExp(`Id="${id}"[^>]*Target="https://clubhouse\\.example/notice"`, "u"),
    );
  });
});
