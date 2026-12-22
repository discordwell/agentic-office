// A clause added to an agreement with a table of contents: the entries that stay are left as they are, in the form the
// table writes them in; one whose number moved has that number struck and the new one written; and the new entry is one
// inserted paragraph, a link with its page as a field where its neighbours are. So the other side sees one entry more.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { acceptedEntries, begin, drawing, fld, para, refusedEntries, run, withTocStyles, WORD_TOC } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** Each heading as the page has it, and what the table shows before and after the tab that parts them. */
type Head = readonly [heading: string, number: string, words: string];
const CLAUSES: readonly Head[] = [
  ["1. The boat", "1", "The boat"],
  ["2. Rent", "2", "Rent"],
  ["3. Repairs", "3", "Repairs"],
  ["4. Ending the hire", "4", "Ending the hire"],
  ["Schedule 1: What is on board", "Schedule 1", "What is on board"],
];

const tab = "<w:r><w:tab/></w:r>";
const entry = ([, number, words]: Head, k: number, count: number, alone: boolean): string => {
  const to = `_Toc7000${k}`;
  const page = `${begin(` PAGEREF ${to} \\h `)}${run("2")}${fld("end")}`;
  const link = `<w:hyperlink w:anchor="${to}">${run(number)}${tab}${run(words)}${tab}${page}</w:hyperlink>`;
  const last = k === count - 1 && !alone ? fld("end") : "";
  return `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${k === 0 ? begin(WORD_TOC) : ""}${link}${last}</w:p>`;
};

const agreement = (heads: readonly Head[] = CLAUSES, alone = true): string =>
  withTocStyles(
    wordFile(
      "Hire of a boat.docx",
      [
        para("Contents"),
        ...heads.map((h, k) => entry(h, k, heads.length, alone)),
        ...(alone ? [`<w:p>${fld("end")}</w:p>`] : []),
        ...heads.flatMap(([heading], k) => [
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${k}" w:name="_Toc7000${k}"/>${run(heading)}<w:bookmarkEnd w:id="${k}"/></w:p>`,
          para(`What the two sides agree under ${heading}.`),
        ]),
      ].join(""),
    ),
  );

const shown = (heads: readonly Head[]): string[] => heads.map(([, n, words]) => `1 ${n}⇥${words}⇥2`);

/** The table's paragraphs in the file: how many hold no change, a change, and are inserted or struck whole. */
function changes(file: string): Record<string, number> {
  const out = { kept: 0, changed: 0, inserted: 0, struck: 0 };
  for (const [p] of mainXml(file).matchAll(/<w:p>(?:(?!<\/w:p>).)*?<w:pStyle w:val="TOC1"\/>(?:(?!<\/w:p>).)*<\/w:p>/gsu)) {
    const mark = /<w:rPr><w:(ins|del) [^>]*\/><\/w:rPr><\/w:pPr>/u.exec(p)?.[1];
    if (mark === "ins") out.inserted++;
    else if (mark === "del") out.struck++;
    else if (/<w:(?:ins|del) /u.test(p)) out.changed++;
    else out.kept++;
  }
  return out;
}

const struckWords = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:delText(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1] ?? "");

/** The body with a clause put in before the line `at`, those after it renumbered as `now` says. */
async function saved(file: string, edit: (lines: string[]) => string[], ...args: string[]): Promise<string> {
  await runAo(["open", file, ...args], {});
  editBody(file, edit);
  const out = await runAo(["save", file], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return out.text;
}

const CLEANING = ["# 4. Cleaning", "The hirer cleans the boat on the last day."];
const withClause = (lines: string[]): string[] =>
  lines.flatMap((l) =>
    / # 4\. Ending the hire$/u.test(l) ? [...CLEANING, l.replace("4. Ending", "5. Ending")] : [l],
  );
const NOW: readonly Head[] = [
  ...CLAUSES.slice(0, 3),
  ["4. Cleaning", "4", "Cleaning"],
  ["5. Ending the hire", "5", "Ending the hire"],
  ...CLAUSES.slice(4),
];

describe("a clause added to an agreement with a table of contents", () => {
  it.each([["ends in a line of its own", true], ["ends in its last entry", false]])(
    "shows as one entry added and one number changed, where the table %s",
    async (_where, alone) => {
      const file = agreement(CLAUSES, alone);
      await saved(file, withClause, "--track");
      expect(acceptedEntries(file)).toEqual(shown(NOW));
      expect(refusedEntries(file)).toEqual(shown(CLAUSES));
      expect(changes(file)).toEqual({ kept: 4, changed: 1, inserted: 1, struck: 0 });
      expect(struckWords(file)).toEqual(["4", "4"]);
    },
  );

  it("shows so too where the entries are plain paragraphs with a tab stop, whose new one is as they are", async () => {
    const looks = (left: number): string =>
      `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs><w:spacing w:after="40"/><w:ind w:left="${left}"/>`;
    const heads: readonly (readonly [number, string])[] = [
      [1, "The boat"], [2, "What is on board"], [2, "Its moorings"], [1, "Rent"], [2, "When it is paid"], [1, "Ending the hire"],
    ];
    const plain = ([level, words]: readonly [number, string], k: number): string =>
      `<w:p><w:pPr>${looks((level - 1) * 340)}</w:pPr>${k === 0 ? begin(WORD_TOC) : ""}${run(words)}${tab}${run("2")}${k === heads.length - 1 ? fld("end") : ""}</w:p>`;
    const file = wordFile(
      "Hire of a boat.docx",
      [...heads.map(plain), ...heads.flatMap(([level, words]) => [para(words, `Heading${level}`), para(`What is agreed on ${words}.`)])].join(""),
    );
    await saved(file, (lines) => lines.map((l) => l.replace("agreed on Rent", "settled on Rent")), "--track");
    expect(struckWords(file)).toEqual(["agreed"]);
    await saved(
      file,
      (lines) => lines.flatMap((l) => (l.endsWith(" ## When it is paid") ? ["## Who pays", "The hirer pays."] : []).concat(l)),
      "--track",
    );
    const list = mainXml(file).split('<w:p><w:pPr><w:pStyle w:val="Heading1"/>')[0] ?? "";
    expect(list).not.toContain("w:delText");
    expect(list).not.toContain("w:pStyle");
    expect([...list.matchAll(/<w:p>(?:(?!<\/w:p>).)*<\/w:p>/gsu)].filter(([p]) => p.includes("<w:ins "))).toHaveLength(1);
    expect(list).toContain(`<w:pPr>${looks(340)}<w:rPr><w:ins `);
    expect(list.replace(/<[^>]+>/gu, "|").split(/\|+/u)).toEqual(expect.arrayContaining(["Who pays"]));
  });

  it("gives the new entry a link to its heading and its page as a field, as the others have", async () => {
    for (const args of [["--track"], []]) {
      const file = agreement();
      await saved(file, withClause, ...args);
      const name = /<w:bookmarkStart [^>]*w:name="(_Toc\d+)"\/>(?:<w:ins [^>]*>)?<w:r>(?:(?!<\/w:p>).)*4\. Cleaning/u.exec(mainXml(file))?.[1];
      expect(name).toBeDefined();
      expect(mainXml(file)).toContain(`HYPERLINK \\l "${name}"`);
      expect(mainXml(file)).toContain(`PAGEREF ${name} \\h`);
      expect(acceptedEntries(file)).toEqual(shown(NOW));
    }
  });

  it("strikes the entry alone of a clause taken out, the first and the last among them", async () => {
    for (const [gone, alone] of [[2, true], [0, true], [4, false]] as const) {
      const file = agreement(CLAUSES, alone);
      const heading = CLAUSES[gone]?.[0] ?? "";
      await saved(
        file,
        (lines) => {
          const at = lines.findIndex((l) => l.endsWith(` # ${heading}`));
          return lines.toSpliced(at, 2);
        },
        "--track",
      );
      expect(acceptedEntries(file)).toEqual(shown(CLAUSES.filter((_, k) => k !== gone)));
      expect(refusedEntries(file)).toEqual(shown(CLAUSES));
      expect(changes(file).struck).toBe(1);
      expect(changes(file).inserted).toBe(0);
    }
  });

  it("shows a renamed clause as its changed words, and a table that fits as no change", async () => {
    const file = agreement();
    await saved(file, (lines) => lines.map((l) => l.replace(/ # 2\. Rent$/u, " # 2. Rent and deposit")), "--track");
    expect(changes(file)).toEqual({ kept: 4, changed: 1, inserted: 0, struck: 0 });
    expect(acceptedEntries(file)[1]).toBe("1 2⇥Rent and deposit⇥2");
    const other = agreement();
    await saved(other, (lines) => lines.map((l) => l.replace("agree under 2. Rent", "settle under 2. Rent")), "--track");
    expect(changes(other)).toEqual({ kept: 5, changed: 0, inserted: 0, struck: 0 });
  });

  it("takes the pages the file is drawn on where an entry is struck and another new", async () => {
    const file = agreement();
    const other = "The two sides ask Mr Teal first.";
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) => {
      const at = lines.findIndex((l) => l.endsWith(" # 2. Rent"));
      return lines.toSpliced(at, 2, "# 2. Settling a quarrel", other);
    });
    const now: Head[] = CLAUSES.map((h, k) => (k === 1 ? ["2. Settling a quarrel", "2", "Settling a quarrel"] : h));
    const pages = now.map(([h], k) => [h, k === 1 ? other : `What the two sides agree under ${h}.`]);
    const out = await runAo(["save", file], drawing([["Contents"], ...pages]));
    expect(out.exit, out.text).toBe(0);
    expect(acceptedEntries(file)).toEqual(now.map(([, n, words], k) => `1 ${n}⇥${words}⇥${k + 2}`));
    expect(refusedEntries(file)).toEqual(shown(CLAUSES));
  });

  it("changes a number again in a second save without a second change on top", async () => {
    const file = agreement();
    await saved(file, withClause, "--track");
    await saved(
      file,
      (lines) =>
        lines.flatMap((l) => {
          if (/# 4\. Cleaning$/u.test(l)) return ["# 4. Fuel", "The hirer pays for the fuel.", l.replace("4.", "5.")];
          return [l.replace(/# 5\. Ending/u, "# 6. Ending")];
        }),
      "--track",
    );
    expect(acceptedEntries(file)).toEqual([
      ...shown(CLAUSES.slice(0, 3)),
      "1 4⇥Fuel⇥2",
      "1 5⇥Cleaning⇥2",
      "1 6⇥Ending the hire⇥2",
      ...shown(CLAUSES.slice(4)),
    ]);
    expect(refusedEntries(file)).toEqual(shown(CLAUSES));
    expect(changes(file)).toEqual({ kept: 4, changed: 1, inserted: 2, struck: 0 });
  });
});
