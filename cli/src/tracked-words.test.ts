// A tracked redline marks what Word marks: the fewest words that differ, each change apart from the next where a kept
// word sits between them, a kept word never struck and typed again; a word that holds more than plain text stays as it
// was; and a paragraph that is itself a tracked insertion carries no tracked formatting change of its own.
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

const RULE =
  "The tenant may keep one small dog in the flat, provided that it is kept on a lead in the shared hallways and garden at all times and is never left alone";
const NEW_RULE =
  "No animals of any kind may be brought into the building without the written consent of the landlord";

describe("a rewritten stretch is struck whole and typed whole, an edit word by word", () => {
  it("strikes a rewritten sentence whole and types it whole, though it keeps three words by chance", async () => {
    const file = await trackedSave(`${RULE}.`, RULE, NEW_RULE);
    expect(changes(paragraphWith(file, "landlord"))).toEqual({ del: [RULE], ins: [NEW_RULE] });
  });

  it.each([
    [
      "a few words kept among long changes",
      "The hall may be booked for private parties on Saturdays only, and the person who books it must be over twenty-one and must sign the hire form in person at the office",
      "Private parties may use the hall on any evening of the week if the booking is made online at least ten days ahead",
    ],
    [
      "words added before its first kept word",
      "Members may borrow up to six books at a time for a period of three weeks, and a book that comes back late costs ten pence for each day it is overdue, payable at the front desk before any further loan is made",
      "The library no longer charges for late returns. Members who keep a book past its date are reminded by email and may not borrow again until it is back",
    ],
  ])(
    "strikes a rewritten sentence whole and types it whole, %s, under a quarter of either side kept",
    async (_what, old, now) => {
      const file = await trackedSave(`${old}.`, old, now);
      expect(changes(paragraphWith(file, old.split(" ")[1] ?? ""))).toEqual({
        del: [old],
        ins: [now],
      });
    },
  );

  it("keeps a whole sentence kept between two rewritten ones, though it is one word", async () => {
    const [a, b] = [
      "Bikes are left in the rack by the north gate overnight",
      "Staff park their cars behind the kitchen block",
    ];
    const [c, d] = [
      "All cycles go into a locked shed at the back",
      "Visitors use a public car park across from here",
    ];
    const file = await trackedSave(`${a}. No. ${b}.`, `${a}. No. ${b}`, `${c}. No. ${d}`);
    expect(changes(paragraphWith(file, "Bikes"))).toEqual({ del: [a, b], ins: [c, d] });
  });

  it("strikes it whole on both sides of a comment's end inside it and types it whole, the comment's markers kept", async () => {
    const [head, tail] = [RULE.slice(0, 33), RULE.slice(33)];
    const file = wordFile(
      "Rules.docx",
      `<w:p><w:commentRangeStart w:id="7"/>${t(head)}<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>${t(`${tail}.`)}</w:p>`,
    );
    withComments(
      file,
      `<w:comment w:id="7" ${OTHER} w:initials="RC"><w:p>${t("Cats too?")}</w:p></w:comment>`,
    );
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) =>
      lines.map((l) => (l.includes("tenant") ? l.replace(RULE, NEW_RULE) : l)),
    );
    const saved = await runAo(["save", file], {});
    const p = paragraphWith(file, "landlord");
    const unmarked = p.replace(
      /<w:commentRange(?:Start|End) w:id="7"\/>|<w:r><w:commentReference w:id="7"\/><\/w:r>/gu,
      "",
    );
    expect({
      exit: saved.exit,
      changes: agents(unmarked),
      markers: (p.match(/<w:comment(?:RangeStart|RangeEnd|Reference) w:id="7"\/>/gu) ?? []).length,
    }).toEqual({ exit: 0, changes: { del: [head, tail], ins: [NEW_RULE] }, markers: 3 });
  });

  it("keeps it word by word where a word it keeps has a look of its own", async () => {
    const [head, tail] = [RULE.slice(0, 11), RULE.slice(14)];
    const file = wordFile(
      "Rules.docx",
      `<w:p>${t(head)}${t("may", "<w:b/>")}${t(`${tail}.`)}</w:p>`,
    );
    await runAo(["open", file, "--track"], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l.includes("tenant")
          ? l.replace(/The tenant.*alone/u, NEW_RULE.replace("may", "**may**"))
          : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    const p = paragraphWith(file, "landlord");
    expect({
      exit: saved.exit,
      bold: /<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>may</u.test(p),
      apart: changes(p).del.length > 1,
    }).toEqual({ exit: 0, bold: true, apart: true });
  });

  it("keeps three figures swapped two words apart as three changes", async () => {
    const file = await trackedSave(
      "Tickets cost 12 for adults, 8 for children, 5 for members.",
      "12 for adults, 8 for children, 5 for",
      "14 for adults, 9 for children, 6 for",
    );
    expect(changes(paragraphWith(file, "Tickets cost"))).toEqual({
      del: ["12", "8", "5"],
      ins: ["14", "9", "6"],
    });
  });

  it("keeps its nouns when a list grows long around them: words only added strike nothing", async () => {
    const file = await trackedSave(
      "Cover means wiring and lighting repairs.",
      "wiring and lighting repairs.",
      "wiring, lighting, heating, plumbing, roofing, glazing, guttering and drainage repairs, and boiler, pump, tank, valve and meter servicing.",
    );
    const c = changes(paragraphWith(file, "Cover means"));
    expect({ del: wordsOf(c.del), ins: wordsOf(c.ins) }).toEqual({
      del: ["and"],
      ins: [
        ...["heating", "plumbing", "roofing", "glazing", "guttering", "and", "drainage"],
        ...["and", "boiler", "pump", "tank", "valve", "and", "meter", "servicing"],
      ],
    });
  });

  it("adds words in one place as one insertion, though they hold a word kept beside them", async () => {
    const file = await trackedSave(
      "The buyer pays at most the price shown.",
      "at most the price",
      "at most £500, and the seller pays at most the price",
    );
    expect(changes(paragraphWith(file, "The buyer"))).toEqual({
      del: [],
      ins: ["£500, and the seller pays at most "],
    });
  });
});
