// Words that hold another author's pending insertion, cleared by a save. Direct, a save never writes their words
// away: the line that would is not written, the rest is, and the refusal names their change and the ↳ line that
// decides it. Tracked, the save's deletion goes inside their insertion, as Word writes it, and their change stays
// pending. With that ↳ line turned to reject or accept, one save decides their change and clears the words: rejected,
// their words go with it; accepted, they are the save's to delete; and no revision is left inside another.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { ins, lineOf, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const INES = 'w:author="Ines Vardy" w:date="2026-12-04T08:30:00Z"';
const HERS = `ins Ines Vardy 2026-12-04T08:30:00Z " Badges go back at the gate."`;
const cell = (...paras: readonly string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
/** A one-cell table whose second paragraph ends with Ines Vardy's pending insertion, between two paragraphs. */
const BODY = [
  p(r("Desk rules.")),
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr>',
  cell(
    p(r("Keys are kept at the front desk.")),
    p(r("Visitors sign in on arrival."), ins(4, INES, " Badges go back at the gate.")),
  ),
  "</w:tr></w:tbl>",
  p(r("Ask at the desk.")),
].join("");

/** The main part's words, its markup taken out. */
const words = (file: string): string => mainXml(file).replace(/<[^>]+>/gu, "");
/** The main part's words once every change is accepted: its deleted words taken out. */
const accepted = (file: string): string =>
  mainXml(file)
    .replace(/<w:del [^>]*\/>/gu, "")
    .replace(/<w:del [^>]*>[\s\S]*?<\/w:del>/gu, "")
    .replace(/<[^>]+>/gu, "")
    .trim();
/** The words of each deletion by the saving author, each outside any other author's change. */
const ownDeleted = (file: string): string[] =>
  marks(mainXml(file)).flatMap((m) => {
    const words = /^del Agent \S+ "(.*)"$/u.exec(m);
    return m.startsWith("del Agent ") ? [words?.[1] ?? m] : [];
  });
const decide =
  (choice: "reject" | "accept") =>
  (l: string): string =>
    l.replace("↳ pending ", `↳ ${choice} `);
const firstCell = (file: string): string => /<w:tc>[\s\S]*?<\/w:tc>/u.exec(mainXml(file))?.[0] ?? "";
const theirs = (file: string): string[] => marks(mainXml(file)).filter((m) => m.includes("Ines Vardy"));

/** The row line emptied as `row` writes it, and her ↳ line kept, turned or taken out. */
function cleared(file: string, row: string, arrow: (l: string) => string | null): void {
  editBody(file, (lines) =>
    lines.flatMap((l) => {
      if (l.includes("Keys are kept")) return [`${l.slice(0, 8)} ${row}`];
      if (l.startsWith("  ↳ pending insertion by Ines Vardy")) {
        const turned = arrow(l);
        return turned === null ? [] : [turned];
      }
      return [l.replace("Ask at the desk.", "Ask at the front desk.")];
    }),
  );
}

describe("a cell emptied whose words hold another author's pending insertion", () => {
  it("direct, is not written while the rest is, and the refusal names her change and the line that decides it", async () => {
    const file = wordFile("Desk rules.docx", BODY);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    cleared(file, "|  |", () => null);
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).toContain('"the desk" → "the front desk"');
    expect(saved.text).toContain(
      "the words hold Ines Vardy's pending insertion; to clear them too, reject it on its ↳ line in this save (or accept it, then the words are yours to delete)",
    );
    expect(saved.text).toContain(
      '↳ reject insertion by Ines Vardy, 2026-12-04: " Badges go back at the gate."',
    );
    expect(saved.text).not.toMatch(/check fails/u);
    expect(marks(mainXml(file))).toEqual([HERS]);
    expect(words(file)).toContain("Keys are kept at the front desk.");
    expect(words(file)).toContain("Ask at the front desk.");
  });

  it("tracked, deletes the words inside her insertion, as Word writes it, and leaves her change pending", async () => {
    const file = wordFile("Desk rules.docx", BODY);
    expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
    cleared(file, "|  |", () => null);
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.text).not.toMatch(/check fails/u);
    const all = marks(mainXml(file));
    expect(all).toContain(HERS);
    expect(all.filter((m) => m.startsWith("del Agent "))).toEqual([
      expect.stringMatching(/"Keys are kept at the front desk\."$/u),
      expect.stringMatching(/"Visitors sign in on arrival\."$/u),
      expect.stringMatching(/" Badges go back at the gate\." in ins Ines Vardy$/u),
    ]);
  });
});

describe("a cell emptied, its ↳ line deciding the pending insertion its words hold", () => {
  it.each(["reject", "accept"] as const)(
    "direct, with %s: one save decides her insertion and leaves the cell one empty paragraph",
    async (choice) => {
      const file = wordFile("Desk rules.docx", BODY);
      expect((await runAo(["open", file], {})).exit).toBe(0);
      cleared(file, "|  |", decide(choice));
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain(`${choice}ed rev:4, insertion by Ines Vardy`);
      expect(marks(mainXml(file))).toEqual([]);
      expect(words(file).trim()).toBe("Desk rules.Ask at the front desk.");
      expect(firstCell(file).match(/<w:p\b/gu)).toHaveLength(1);
    },
  );

  it.each([
    ["reject", ["Keys are kept at the front desk.", "Visitors sign in on arrival."]],
    ["accept", ["Keys are kept at the front desk.", "Visitors sign in on arrival. Badges go back at the gate."]],
  ] as const)(
    "tracked, with %s: her insertion is decided and the cell's words are the saving author's deletions",
    async (choice, deleted) => {
      const file = wordFile("Desk rules.docx", BODY);
      expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
      cleared(file, "|  |", decide(choice));
      const saved = await runAo(["save", file, "--track"], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(theirs(file)).toEqual([]);
      expect(ownDeleted(file).join("")).toBe(deleted.join(""));
      expect(accepted(file)).toBe("Desk rules.Ask at the front desk.");
      const last = firstCell(file).split("<w:p>").at(-1) ?? "";
      expect(last).not.toMatch(/<w:rPr><w:del /u);
    },
  );
});

describe("a table deleted whose cell holds a pending insertion, its ↳ line deciding it", () => {
  it.each([
    ["directly", "reject", false],
    ["directly", "accept", false],
    ["tracked", "reject", true],
    ["tracked", "accept", true],
  ] as const)("%s, with %s: one save decides it and deletes the table", async (_, choice, track) => {
    const file = wordFile("Desk rules.docx", BODY);
    const mode = track ? ["--track"] : [];
    expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.includes("⟦table") || l.includes("Keys are kept") ? [] : [decide(choice)(l)])),
    );
    const saved = await runAo(["save", file, ...mode], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain(`${choice}ed rev:4, insertion by Ines Vardy`);
    expect(theirs(file)).toEqual([]);
    expect(accepted(file)).toBe("Desk rules.Ask at the desk.");
    if (!track) expect(mainXml(file)).not.toContain("<w:tbl>");
  });
});

describe("a line edited to take out every word of a pending insertion, its ↳ line deciding it", () => {
  const LOBBY = [
    p(r("Desk rules.")),
    p(r("The lobby opens at seven."), ins(6, INES, " Guests wait by the door.")),
    p(r("Ask at the desk.")),
  ].join("");

  it.each([
    ["directly", "reject", false],
    ["directly", "accept", false],
    ["tracked", "reject", true],
    ["tracked", "accept", true],
  ] as const)("%s, with %s: one save decides it and the line reads as written", async (_, choice, track) => {
    const file = wordFile("Lobby.docx", LOBBY);
    const mode = track ? ["--track"] : [];
    expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.map((l) => (l.includes("The lobby opens") ? `${l.slice(0, 8)} The lobby opens.` : decide(choice)(l))),
    );
    const saved = await runAo(["save", file, ...mode], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(theirs(file)).toEqual([]);
    expect(accepted(file)).toBe("Desk rules.The lobby opens.Ask at the desk.");
    expect(lineOf(file, "The lobby")).toMatch(/\} The lobby opens\.$/u);
    if (!track) expect(marks(mainXml(file))).toEqual([]);
  });
});
