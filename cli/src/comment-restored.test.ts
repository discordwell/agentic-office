// A comment on words a reject in the same save brings back is written on those words as the file then holds them, in
// a paragraph and in a table's cell, with no kept word beside them taken in and no note that says one is; a comment
// on words a pending deletion strikes in a cell is written as one on such words in a paragraph is, its note naming the
// row's line.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HEDDA = 'w:author="Hedda Wrenfold" w:date="2026-11-04T10:00:00Z"';
const cell = (para: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para}</w:tc>`;
const row = (a: string, b: string): string => `<w:tr>${cell(p(r(a)))}${cell(b)}</w:tr>`;
const table =
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  row("Item", p(r("Price"))) +
  row("Rope", p(r("Each costs "), del(41, HEDDA, "30"), ins(42, HEDDA, "35"), r(" pence"))) +
  row("Bell oil", p(r("Sold"), del(43, HEDDA, " only"), r(" at the vestry"))) +
  "</w:tbl>";
const rota = (): string =>
  wordFile(
    "Tower prices.docx",
    `${p(r("Ringers pay "), del(44, HEDDA, "nine"), ins(45, HEDDA, "twelve"), r(" pence a week."))}${table}`,
  );

/** The ↳ lines of `pick`'s changes turned to "reject", and `comment` written under the last of them. */
function rejectAndComment(file: string, pick: (l: string) => boolean, comment: string): void {
  editBody(file, (ls) => {
    const last = ls.findLastIndex(pick);
    return ls.flatMap((l, i) => {
      const turned = pick(l) ? l.replace("↳ pending ", "↳ reject ") : l;
      return i === last ? [turned, `  ↳ comment on "${comment}": Check this.`] : [turned];
    });
  });
}
const hedda = (words: string) => (l: string) =>
  new RegExp(`↳ pending (deletion|insertion) by Hedda Wrenfold, [^:]*: "(${words})"$`, "u").test(l);

async function saved(file: string): Promise<string> {
  const s = await runAo(["save", file], {});
  expect(s.exit, s.text).toBe(0);
  return s.text;
}

describe("a comment on words a reject in the same save brings back", () => {
  it("in a paragraph sits on those words alone", async () => {
    const file = rota();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    rejectAndComment(file, hedda("nine|twelve"), "nine");
    const said = await saved(file);
    expect(said).not.toContain("also takes in the kept word");
    expect(bodyLines(file)).toContain('  ↳ comment #1 by Author on "nine": Check this.');
    expect(mainXml(file)).toMatch(
      /Ringers pay <\/w:t><\/w:r><w:commentRangeStart w:id="(\d+)"\/><w:r><w:t[^>]*>nine<\/w:t><\/w:r><w:commentRangeEnd w:id="\1"\/>/u,
    );
  });

  it("in a table's cell is written on them", async () => {
    const file = rota();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    rejectAndComment(file, hedda(" only"), "Sold only at the vestry");
    const said = await saved(file);
    expect(said).not.toContain("also takes in the kept word");
    expect(bodyLines(file)).toEqual(
      expect.arrayContaining([
        expect.stringMatching(/\| Bell oil \| Sold only at the vestry \|$/u),
        '  ↳ comment #1 by Author on "Sold only at the vestry": Check this.',
      ]),
    );
    expect(marks(mainXml(file))).not.toContain('del Hedda Wrenfold 2026-11-04T10:00:00Z " only"');
  });
});

it("a comment on words a pending deletion strikes in a cell is written, a kept word beside them taken in", async () => {
  const file = rota();
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const at = bodyLines(file).findIndex((l) => l.includes("| Rope |")) + 1;
  expect(at).toBeGreaterThan(0);
  editBody(file, (ls) =>
    ls.flatMap((l) =>
      hedda("35")(l) ? [l, '  ↳ comment on "30": Was this the old price?'] : [l],
    ),
  );
  const said = await saved(file);
  expect(said).toContain(
    `note: body.md line ${at}: the comment on "30" also takes in the kept word "costs"`,
  );
  expect(bodyLines(file)).toEqual(
    expect.arrayContaining([expect.stringMatching(/↳ comment #1 by Author on "30" .*: Was this the old price\?$/u)]),
  );
});
