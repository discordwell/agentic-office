// ao bring of part of a copy (--only): the changes whose words hold the words given, or where none does, what the
// copy did in the paragraphs that hold them; nothing is said of what it was not asked to bring, and words that name
// nothing in the copies are said once.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, removeCopies } from "./testing/files.ts";
import { CASPIAN, del, ins, p, pondRules, r } from "./testing/pond.ts";
import { mainXml, withComments } from "./testing/word.ts";

afterEach(removeCopies);

/** Caspian: three changes in three paragraphs, and a comment on "warden". */
const caspian = (): string => {
  const f = pondRules("Pond rules (Caspian).docx", {
    pond: p(
      r("The pond holds "),
      del(21, CASPIAN, "about 4,000"),
      ins(22, CASPIAN, "nearly 5,000"),
      r(" litres of water."),
    ),
    fish: p(
      r("Members feed the fish "),
      del(24, CASPIAN, "twice"),
      ins(25, CASPIAN, "three times"),
      r(" a week in summer."),
    ),
    sluice: p(
      r("The sluice is opened only by the "),
      '<w:commentRangeStart w:id="5"/>',
      r("warden"),
      '<w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>',
      r("."),
    ),
    shed: p(
      r("Volunteers meet at the shed on the "),
      del(26, CASPIAN, "last"),
      ins(27, CASPIAN, "first"),
      r(" Saturday."),
    ),
  });
  withComments(
    f,
    `<w:comment w:id="5" ${CASPIAN}><w:p w14:paraId="3C4D5E01"><w:r><w:t>Or the bailiff?</w:t></w:r></w:p></w:comment>`,
  );
  return f;
};

const changesOf = (xml: string): string[] =>
  [
    ...xml.matchAll(new RegExp(`<w:(ins|del) w:id="\\d+" ${CASPIAN}>([\\s\\S]*?)</w:\\1>`, "gu")),
  ].map((m) => `${m[1]} ${/<w:(?:t|delText)[^>]*>([^<]*)</u.exec(m[2] ?? "")?.[1] ?? ""}`);

describe("ao bring --only", () => {
  it("brings the one change whose words hold the words given, and names nothing else", async () => {
    const file = pondRules("Pond rules.docx");
    const said = await runAo(["bring", file, caspian(), "--only", "nearly 5,000"], {});
    expect(said.exit, said.text).toBe(0);
    expect(changesOf(mainXml(file))).toEqual(["del about 4,000", "ins nearly 5,000"]);
    expect(said.text).toContain("Caspian Threlfall 2 changes, 0 comments");
    expect(said.text).not.toContain("Not brought as it stood");
    expect(mainXml(file, "/word/comments.xml")).not.toContain("bailiff");
  });

  it("brings what a copy did in the paragraph whose words it is given", async () => {
    const file = pondRules("Pond rules.docx");
    const said = await runAo(["bring", file, caspian(), "--only", "warden"], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain("Caspian Threlfall 0 changes, 1 comment");
    expect(said.text).not.toContain("Not brought as it stood");
    expect(changesOf(mainXml(file))).toEqual([]);
    expect(bodyLines(file)).toEqual(
      expect.arrayContaining([
        expect.stringMatching(/↳ comment #1 by Caspian Threlfall on "warden": Or the bailiff\?$/u),
      ]),
    );
  });

  it("says once of words that name nothing in the copies", async () => {
    const file = pondRules("Pond rules.docx");
    const said = await runAo(["bring", file, caspian(), "--only", "heron"], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain(
      'No change, comment, paragraph or row of the copies holds "heron": nothing is brought for it.',
    );
    expect(mainXml(file)).not.toMatch(/<w:(ins|del) /u);
  });
});
