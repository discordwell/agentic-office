// A tracked redline reads like a person's: changed words close together in one phrase are one deletion and one
// insertion of that phrase (a kept stretch of fewer than three words between two changes goes with them, when it is
// plain text in the look of its neighbours and holds nothing else), and a paragraph that is itself a tracked
// insertion carries no tracked formatting change of its own.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p>${pPr}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** The paragraph of the main part that holds `words`, inserted or deleted text included. */
function paragraphWith(file: string, words: string): string {
  const found = mainXml(file)
    .split(/(?=<w:p[ >])/u)
    .find((p) => p.replace(/<[^>]+>/gu, "").includes(words));
  if (found === undefined) throw new Error(`no paragraph holds ${words}`);
  return found.slice(0, found.indexOf("</w:p>") + 6);
}

/** Each deletion's and insertion's text in a paragraph, in order. */
const changes = (p: string): { del: string[]; ins: string[] } => ({
  del: [...p.matchAll(/<w:del [^>]*>(.*?)<\/w:del>/gu)].map((m) =>
    (m[1] ?? "").replace(/<[^>]+>/gu, ""),
  ),
  ins: [...p.matchAll(/<w:ins [^>]*>(.*?)<\/w:ins>/gu)].map((m) =>
    (m[1] ?? "").replace(/<[^>]+>/gu, ""),
  ),
});

async function trackedSave(text: string, from: string, to: string): Promise<string> {
  const file = wordFile("Notes.docx", para(text));
  await runAo(["open", file, "--track"], {});
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
  const saved = await runAo(["save", file], {});
  if (saved.exit !== 0) throw new Error(saved.text);
  return file;
}

describe("a tracked replacement", () => {
  it("strikes and inserts changed words with one kept word between them as one phrase", async () => {
    const file = await trackedSave(
      "Store each kit below 8 degrees in the cold room.",
      "below 8 degrees in",
      "between 2 and 5 degrees, not frozen, in",
    );
    expect(changes(paragraphWith(file, "Store each kit"))).toEqual({
      del: ["below 8 degrees"],
      ins: ["between 2 and 5 degrees, not frozen,"],
    });
  });

  it("joins two changes two words apart, and keeps two changes three words apart apart", async () => {
    const near = await trackedSave(
      "Ship two boxes by road to the depot.",
      "two boxes by road",
      "four boxes by rail",
    );
    const far = await trackedSave(
      "Ship two large boxes by road to the depot.",
      "two large boxes by road",
      "four large boxes by rail",
    );
    expect({
      near: changes(paragraphWith(near, "Ship")),
      far: changes(paragraphWith(far, "Ship")),
    }).toEqual({
      near: { del: ["two boxes by road"], ins: ["four boxes by rail"] },
      far: { del: ["two", "road"], ins: ["four", "rail"] },
    });
  });
});

/** The words of each change, in order, its spaces and marks aside. */
const wordsOf = (pieces: readonly string[]): string[] =>
  pieces.flatMap((s) => s.match(/[\p{L}\p{N}£,]*[\p{L}\p{N}]/gu) ?? []);

describe("a tracked save marks the fewest words that differ", () => {
  it("keeps a word both texts hold where a list grows around it, never deleting it and typing it again", async () => {
    const file = await trackedSave(
      "Cover means wiring and lighting repairs.",
      "wiring and lighting repairs.",
      "wiring, lighting and heating repairs, and boiler and pump servicing.",
    );
    const c = changes(paragraphWith(file, "Cover means"));
    expect({ del: wordsOf(c.del), ins: wordsOf(c.ins) }).toEqual({
      del: ["and"],
      ins: ["and", "heating", "and", "boiler", "and", "pump", "servicing"],
    });
  });

  it("keeps it too where the list shrinks back", async () => {
    const file = await trackedSave(
      "Cover means wiring, lighting and heating repairs, and boiler and pump servicing.",
      "wiring, lighting and heating repairs, and boiler and pump servicing.",
      "wiring and lighting repairs.",
    );
    const c = changes(paragraphWith(file, "Cover means"));
    expect({ del: wordsOf(c.del), ins: wordsOf(c.ins) }).toEqual({
      del: ["and", "heating", "and", "boiler", "and", "pump", "servicing"],
      ins: ["and"],
    });
  });

  it("tracks two changed words with one kept word between them as two changes", async () => {
    const file = await trackedSave(
      "Water the beds on Monday at noon.",
      "Monday at noon",
      "Friday at dusk",
    );
    expect(changes(paragraphWith(file, "Water the beds"))).toEqual({
      del: ["Monday", "noon"],
      ins: ["Friday", "dusk"],
    });
  });

  it("adds words between two kept words as one insertion, striking no space", async () => {
    const file = await trackedSave(
      "Store each kit below 8 degrees in the cold room.",
      "degrees in",
      "degrees, not frozen, in",
    );
    expect(changes(paragraphWith(file, "Store each kit"))).toEqual({
      del: [],
      ins: [", not frozen,"],
    });
  });

  it("marks only the changed sums and months of a schedule that gains a part, its kept words unmarked", async () => {
    const file = await trackedSave(
      "The fee is paid in two parts: £4,000 by 1 March and £4,000 by 1 June.",
      "two parts: £4,000 by 1 March and £4,000 by 1 June.",
      "three parts: £3,000 by 1 April, £3,000 by 1 June and £2,000 by 1 August.",
    );
    const c = changes(paragraphWith(file, "The fee is paid"));
    expect({ del: c.del.map((s) => s.trim()), ins: c.ins.map((s) => s.trim()) }).toEqual({
      del: ["two", "£4,000", "March and £4,000"],
      ins: ["three", "£3,000", "April, £3,000", "and £2,000 by 1 August"],
    });
  });
});

const t = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const OTHER = 'w:author="Rui Costa" w:date="2026-10-05T08:00:00Z"';
/** "Water the beds on Monday first noon each day." with the kept word "first" held as each case says. */
const GAPS: readonly (readonly [string, string, RegExp])[] = [
  ["bold", t("first", "<w:b/>"), /<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>first</u],
  [
    "in a colour",
    t("first", '<w:color w:val="2E75B6"/>'),
    /<w:color w:val="2E75B6"\/><\/w:rPr><w:t[^>]*>first</u,
  ],
  [
    "a link",
    `<w:hyperlink w:anchor="beds">${t("first")}</w:hyperlink>`,
    /<w:hyperlink w:anchor="beds">(?:(?!<\/w:hyperlink>).)*<w:t[^>]*>first</u,
  ],
  [
    "a comment's anchor",
    `<w:commentRangeStart w:id="7"/>${t("first")}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>`,
    /<w:commentRangeStart [^>]*\/>(?:(?!<w:commentRangeEnd).)*>first<\/w:t>/u,
  ],
  [
    "a bookmark",
    `<w:bookmarkStart w:id="3" w:name="beds"/>${t("first")}<w:bookmarkEnd w:id="3"/>`,
    /<w:bookmarkStart [^>]*w:name="beds"\/>(?:(?!<w:bookmarkEnd).)*>first<\/w:t>/u,
  ],
  [
    "another author's insertion",
    `<w:ins w:id="40" ${OTHER}>${t("first")}</w:ins>`,
    /<w:ins [^>]*w:author="Rui Costa"[^>]*>(?:(?!<\/w:ins>).)*<w:t[^>]*>first</u,
  ],
];

/** The agent's own deletions' and insertions' text in a paragraph, in order, one per span Word shows as one. */
const agents = (p: string): { del: string[]; ins: string[] } =>
  changes(
    p
      .replace(/<w:(ins|del) [^>]*w:author="(?!Agent")[^"]*"[^>]*>.*?<\/w:\1>/gu, "")
      .replace(/<\/w:(ins|del)><w:\1 [^>]*w:author="Agent"[^>]*>/gu, ""),
  );

describe("a tracked replacement around a word that holds more than plain text", () => {
  it.each(GAPS)(
    "tracks the changes beside a word %s word by word, and keeps the word as it was",
    async (_what, gap, holds) => {
      const file = wordFile(
        "Beds.docx",
        `<w:p>${t("Water the beds on Monday ")}${gap}${t(" noon each day.")}</w:p>`,
      );
      withComments(
        file,
        `<w:comment w:id="7" ${OTHER} w:initials="RC"><w:p>${t("Which tap?")}</w:p></w:comment>`,
      );
      await runAo(["open", file, "--track"], {});
      editBody(file, (lines) =>
        lines.map((l) =>
          l.includes("Water") ? l.replace("Monday", "Friday").replace(" noon", " dusk") : l,
        ),
      );
      const saved = await runAo(["save", file], {});
      const p = paragraphWith(file, "Water the beds");
      expect({ exit: saved.exit, changes: agents(p), holds: holds.test(p) }).toEqual({
        exit: 0,
        changes: { del: ["Monday", "noon"], ins: ["Friday", "dusk"] },
        holds: true,
      });
    },
  );

  it("joins the changes over plain text in the look of its neighbours, though split into runs", async () => {
    const look = '<w:color w:val="2E75B6"/>';
    const file = wordFile(
      "Beds.docx",
      `<w:p>${t("Water the beds on Monday ", look)}${t("first", look)}${t(" noon each day.", look)}</w:p>`,
    );
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l.includes("Water") ? l.replace("Monday", "Friday").replace(" noon", " dusk") : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, changes: agents(paragraphWith(file, "Water the beds")) }).toEqual({
      exit: 0,
      changes: { del: ["Monday first noon"], ins: ["Friday first dusk"] },
    });
  });
});

describe("a new paragraph in a tracked save", () => {
  it.each([
    ["in the save that adds it", 1],
    ["in a later save", 2],
  ])(
    "takes its own look %s with no tracked formatting change, its insertion alone tracked",
    async (_when, saves) => {
      const look = '<w:pPr><w:spacing w:after="100"/><w:ind w:left="720" w:hanging="720"/></w:pPr>';
      const file = wordFile(
        "Steps.docx",
        [para("4.1 Unpack the crate.", look), para("4.2 Check the seals.", look)].join(""),
      );
      await runAo(["open", file, "--track"], {});
      const LOOK = "[indent 36 pt · hanging 36 pt · 5 pt after] ";
      const line = "4.1a Count the parts.";
      editBody(file, inserted("4.1 Unpack the crate.", saves === 1 ? `${LOOK}${line}` : line));
      let saved = await runAo(["save", file], {});
      // The later save gives it a deeper indent than its neighbours': 54 pt, 1080 twentieths of a point.
      const left = saves === 1 ? 720 : 1080;
      if (saves === 2) {
        const deeper = "[indent 54 pt · hanging 36 pt · 5 pt after] ";
        editBody(file, (lines) =>
          lines.map((l) => l.replace(/\}\s*(?:\[[^\]]*\]\s*)?4\.1a /u, `} ${deeper}4.1a `)),
        );
        saved = await runAo(["save", file], {});
      }
      const p = paragraphWith(file, line);
      expect({
        exit: saved.exit,
        inserted: /<w:pPr>.*<w:rPr><w:ins [^>]*\/><\/w:rPr>.*<\/w:pPr>/u.test(p),
        indent: new RegExp(`<w:ind w:left="${left}" w:hanging="720"/>`, "u").test(p),
        formatChange: p.includes("PrChange"),
      }).toEqual({ exit: 0, inserted: true, indent: true, formatChange: false });
    },
  );
});
