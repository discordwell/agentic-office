// ao bring where copies meet: the same change in two copies is written once and the receipt names who else made it;
// two reviewers' different words for the same words are both pending side by side, the deletion once; deletions
// that overlap but differ write the first copy's and the other's as a comment, both named; a change made without
// tracking is named with both texts and left as the file has it; a change to the file's own pending change is left
// out and named; a comment on words another copy deletes takes in the kept word before them, in ao's own form for a
// comment on struck words, so that Word shows it, and the receipt says so; what the bring does not carry is named.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const del = (id: number, who: string, t: string): string =>
  `<w:del w:id="${id}" ${who}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`;
const ins = (id: number, who: string, t: string): string =>
  `<w:ins w:id="${id}" ${who}><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:ins>`;

const ISOLDE = 'w:author="Isolde Varnham" w:date="2026-12-01T09:00:00Z"';
const TOBIN = 'w:author="Tobin Oakhurst" w:date="2026-12-02T10:30:00Z"';
const PERRIN = 'w:author="Perrin Ashgrove" w:date="2026-11-20T08:00:00Z"';

const FEE = "Members pay a fee of forty pounds a year.";
const OARS = "Oars are kept in the rack by the north wall.";
const GUESTS = "Guests may row once a season with a member beside them.";
const OPENS = "The boathouse opens at seven and closes at dusk.";

/** The file, and copies of it, each with the paragraphs given and the rest as the file has them. */
const doc = (
  name: string,
  at: Partial<Record<"fee" | "oars" | "guests" | "opens", string>> = {},
): string =>
  wordFile(
    name,
    [
      at.fee ?? p(r(FEE)),
      at.oars ?? p(r(OARS)),
      at.guests ?? p(r(GUESTS)),
      at.opens ?? p(r(OPENS)),
    ].join(""),
  );

const elements = (xml: string, kind: "ins" | "del"): string[] =>
  [
    ...xml.matchAll(
      new RegExp(`<w:${kind} w:id="\\d+" w:author="([^"]+)"[^>]*>([\\s\\S]*?)</w:${kind}>`, "gu"),
    ),
  ].map(
    (m) =>
      `${m[1]}: ${[...(m[2] ?? "").matchAll(/<w:(?:t|delText)[^>]*>([^<]*)</gu)].map((t) => t[1]).join("")}`,
  );

describe("ao bring, where copies meet", () => {
  it("writes the same change once and names who else made it", async () => {
    const file = doc("Rules.docx");
    const a = doc("Rules (Isolde).docx", {
      oars: p(r("Oars are kept in the rack"), del(11, ISOLDE, " by the north wall"), r(".")),
    });
    const b = doc("Rules (Tobin).docx", {
      oars: p(r("Oars are kept in the rack"), del(21, TOBIN, " by the north wall"), r(".")),
    });
    const said = await runAo(["bring", file, a, b], {});
    expect(said.exit, said.text).toBe(0);
    expect(elements(mainXml(file), "del")).toEqual(["Isolde Varnham:  by the north wall"]);
    expect(said.text).toContain(
      'In "Oars are kept in the rack by the north wall.", Tobin Oakhurst (Rules (Tobin).docx) made the same change as Isolde Varnham: brought once, under Isolde Varnham.',
    );
  });

  it("puts two reviewers' words for the same words side by side, the deletion once", async () => {
    const file = doc("Rules.docx");
    const a = doc("Rules (Isolde).docx", {
      fee: p(
        r("Members pay a fee of "),
        del(11, ISOLDE, "forty"),
        ins(12, ISOLDE, "forty-five"),
        r(" pounds a year."),
      ),
    });
    const b = doc("Rules (Tobin).docx", {
      fee: p(
        r("Members pay a fee of "),
        del(21, TOBIN, "forty"),
        ins(22, TOBIN, "fifty"),
        r(" pounds a year."),
      ),
    });
    const said = await runAo(["bring", file, a, b], {});
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    expect(elements(xml, "del")).toEqual(["Isolde Varnham: forty"]);
    expect(elements(xml, "ins")).toEqual(["Isolde Varnham: forty-five", "Tobin Oakhurst: fifty"]);
    expect(said.text).toContain(
      'both replaced "forty", with "forty-five" and "fifty": both insertions are pending side by side, the deletion under Isolde Varnham. To take one, reject the other\'s insertion.',
    );
  });

  it("writes the first of two overlapping deletions and names both", async () => {
    const file = doc("Rules.docx");
    const a = doc("Rules (Isolde).docx", {
      oars: p(r("Oars are kept "), del(11, ISOLDE, "in the rack "), r("by the north wall.")),
    });
    const b = doc("Rules (Tobin).docx", {
      oars: p(r("Oars are kept in the "), del(21, TOBIN, "rack by the north "), r("wall.")),
    });
    const said = await runAo(["bring", file, a, b], {});
    expect(said.exit, said.text).toBe(0);
    expect(elements(mainXml(file), "del")).toEqual(["Isolde Varnham: in the rack "]);
    expect(said.text).toContain(
      'Clash in "Oars are kept in the rack by the north wall.": Isolde Varnham deleted "in the rack ", and Tobin Oakhurst (Rules (Tobin).docx) deleted "rack by the north ". Isolde Varnham\'s is pending; Tobin Oakhurst\'s is set aside in a comment on those words',
    );
  });

  it("names a change made without tracking with both texts, and leaves the paragraph as the file has it", async () => {
    const file = doc("Rules.docx");
    const a = doc("Rules (Isolde).docx", {
      opens: p(
        r("The boathouse opens at seven and closes at nine."),
        ins(11, ISOLDE, " Lock the gate."),
      ),
      fee: p(r("Members pay a fee of forty pounds a year"), ins(12, ISOLDE, " in advance"), r(".")),
    });
    const said = await runAo(["bring", file, a], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain(
      'Rules (Isolde).docx changed "The boathouse opens at seven and closes at dusk." without tracking, to "The boathouse opens at seven and closes at nine.": left as the file has it',
    );
    expect(elements(mainXml(file), "ins")).toEqual(["Isolde Varnham:  in advance"]);
    expect(mainXml(file)).not.toContain("Lock the gate");
  });

  it("leaves out a change to the file's own pending change, and names it", async () => {
    const pending = p(
      r("The boathouse opens at seven"),
      ins(5, PERRIN, " sharp"),
      r(" and closes at dusk."),
    );
    const file = doc("Rules.docx", { opens: pending });
    const a = doc("Rules (Isolde).docx", {
      opens: p(
        r("The boathouse opens at seven"),
        `<w:ins w:id="5" ${PERRIN}><w:del w:id="11" ${ISOLDE}><w:r><w:delText xml:space="preserve"> sharp</w:delText></w:r></w:del></w:ins>`,
        r(" and closes at dusk."),
      ),
      oars: p(r("Oars are kept in the rack by the "), del(12, ISOLDE, "north "), r("wall.")),
    });
    const said = await runAo(["bring", file, a], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain(
      'Isolde Varnham (Rules (Isolde).docx) deleted " sharp" where the file\'s own pending change is: left out',
    );
    expect(elements(mainXml(file), "del")).toEqual(["Isolde Varnham: north "]);
    expect(elements(mainXml(file), "ins")).toEqual(["Perrin Ashgrove:  sharp"]);
  });

  it("names what it does not carry across: a new note, a whole new table", async () => {
    const file = doc("Rules.docx");
    const cell = `<w:tc><w:p><w:pPr><w:rPr><w:ins w:id="61" ${ISOLDE}/></w:rPr></w:pPr><w:ins w:id="62" ${ISOLDE}><w:r><w:t>Heron</w:t></w:r></w:ins></w:p></w:tc>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:ins w:id="60" ${ISOLDE}/></w:trPr>${cell}</w:tr></w:tbl>`;
    const a = wordFileWithNotes(
      "Rules (Isolde).docx",
      [
        p(r(FEE)),
        p(
          r("Oars are kept in the rack by the north wall"),
          `<w:ins w:id="11" ${ISOLDE}><w:r><w:footnoteReference w:id="1"/></w:r></w:ins>`,
          r("."),
        ),
        table,
        p(r(GUESTS)),
        p(r(OPENS)),
      ].join(""),
      ["The rack holds twelve pairs."],
    );
    const said = await runAo(["bring", file, a], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain(
      `In "${OARS}", Isolde Varnham's change (typed "⟦note⟧") holds a picture, link, note or field that ao does not carry from one file to another: not brought.`,
    );
    expect(said.text).toContain(
      "Rules (Isolde).docx inserts a whole table, tracked, which ao bring does not carry: not brought.",
    );
    expect(mainXml(file)).not.toMatch(/<w:(ins|del) /u);
  });

  it("keeps a comment's range on words another copy deletes", async () => {
    const file = doc("Rules.docx");
    const a = doc("Rules (Isolde).docx", {
      guests: p(
        r("Guests may row "),
        '<w:commentRangeStart w:id="3"/>',
        r("once a season"),
        '<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>',
        r(" with a member beside them."),
      ),
    });
    withComments(
      a,
      `<w:comment w:id="3" ${ISOLDE}><w:p w14:paraId="2B3C4D01"><w:r><w:t>Twice a season?</w:t></w:r></w:p></w:comment>`,
    );
    const b = doc("Rules (Tobin).docx", {
      guests: p(
        r("Guests may row "),
        del(21, TOBIN, "once a season "),
        r("with a member beside them."),
      ),
    });
    const said = await runAo(["bring", file, a, b], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain("Isolde Varnham 0 changes, 1 comment");
    expect(said.text).toContain("Tobin Oakhurst 1 change, 0 comments");
    expect(said.text).toContain(
      `Isolde Varnham's comment "Twice a season?" (Rules (Isolde).docx) sits on words another copy deletes, so its range now takes in "row" beside them, as Word shows no comment on deleted words alone.`,
    );
    // ao's own form for a comment on struck words: from the kept word before, end and reference after the deletion.
    expect(mainXml(file)).toMatch(
      /<w:commentRangeStart w:id="(\d+)"\/><w:r><w:t xml:space="preserve">row <\/w:t><\/w:r><w:del w:id="\d+" w:author="Tobin Oakhurst"[^>]*><w:r><w:delText xml:space="preserve">once a season <\/w:delText><\/w:r><\/w:del><w:commentRangeEnd w:id="\1"\/><w:r><w:commentReference w:id="\1"\/><\/w:r>/u,
    );
    const lines = bodyLines(file);
    expect(lines).toEqual(
      expect.arrayContaining([
        expect.stringMatching(
          /↳ comment #1 by Isolde Varnham on "once a season" \(its range takes in "row" so that Word shows it.*: Twice a season\?$/u,
        ),
      ]),
    );
    expect(lines.filter((l) => l.includes("↳ pending deletion by Tobin Oakhurst"))).toEqual([
      expect.stringContaining('"once a season "'),
    ]);
  });
});
