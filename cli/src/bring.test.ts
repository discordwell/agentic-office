// ao bring on three reviewers' copies of one document: each copy holds a deletion, an insertion, a rewrite and a
// comment, in places no other copy touches. Each change comes into the file under its reviewer's name and date with
// the extent the copy gives it (a whole-sentence rewrite one deletion and one insertion), each comment on the words
// it quotes in its copy. The folder then lists them as any author's pending changes: rejecting them all gives the file
// as it was, accepting them all every reviewer's words, and ao undo takes the bring back.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const del = (id: number, who: string, t: string): string =>
  `<w:del w:id="${id}" ${who}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`;
const ins = (id: number, who: string, t: string): string =>
  `<w:ins w:id="${id}" ${who}><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:ins>`;
const noted = (id: number, t: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${r(t)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const note = (id: number, who: string, t: string, para: string): string =>
  `<w:comment w:id="${id}" ${who}><w:p w14:paraId="${para}"><w:r><w:t>${t}</w:t></w:r></w:p></w:comment>`;

const ISOLDE = 'w:author="Isolde Varnham" w:date="2026-12-01T09:00:00Z"';
const TOBIN = 'w:author="Tobin Oakhurst" w:date="2026-12-02T10:30:00Z"';
const COSIMA = 'w:author="Cosima Treloar" w:date="2026-12-03T14:15:00Z"';

const LINES = [
  "The Kittiwake Rowing Club meets on the first Monday of each month.",
  "Members pay the fee of forty pounds a year.",
  "The boathouse opens at seven and closes at dusk.",
  "Guests may row once a season with a member beside them.",
  "Every crew signs the river log before it launches.",
  "Oars are kept in the rack by the north wall.",
  "The committee answers to the members at the spring meeting.",
  "Lost property goes to the office by the slipway door.",
  "Juniors row only with a coach on the bank.",
];
const BASE = LINES.map((t) => p(r(t))).join("");
const REWRITE = "Rowers may launch from seven until half an hour before dusk.";

/** Isolde: a deletion (P1), an insertion (P2), a whole-sentence rewrite (P3), a comment (P7). */
const isolde = (): string => {
  const f = wordFile(
    "Rules (Isolde).docx",
    [
      p(
        r("The Kittiwake Rowing Club meets on the first Monday"),
        del(11, ISOLDE, " of each month"),
        r("."),
      ),
      p(r("Members pay the "), ins(12, ISOLDE, "annual "), r("fee of forty pounds a year.")),
      p(del(13, ISOLDE, LINES[2] ?? ""), ins(14, ISOLDE, REWRITE)),
      p(r(LINES[3] ?? "")),
      p(r(LINES[4] ?? "")),
      p(r(LINES[5] ?? "")),
      p(r("The committee answers to the members at the "), noted(5, "spring meeting"), r(".")),
      p(r(LINES[7] ?? "")),
      p(r(LINES[8] ?? "")),
    ].join(""),
  );
  withComments(f, note(5, ISOLDE, "Should this be the autumn meeting?", "1A2B3C01"));
  return f;
};

/** Tobin: a deletion (P4), an insertion (P5), a rewrite of two words (P6), a comment (P8). */
const tobin = (): string => {
  const f = wordFile(
    "Rules (Tobin).docx",
    [
      p(r(LINES[0] ?? "")),
      p(r(LINES[1] ?? "")),
      p(r(LINES[2] ?? "")),
      p(r("Guests may row "), del(21, TOBIN, "once a season "), r("with a member beside them.")),
      p(
        r("Every crew signs the river log before it launches"),
        ins(22, TOBIN, " and after it lands"),
        r("."),
      ),
      p(
        r("Oars are kept in the rack by the "),
        del(23, TOBIN, "north wall"),
        ins(24, TOBIN, "boathouse door"),
        r("."),
      ),
      p(r(LINES[6] ?? "")),
      p(r("Lost property goes to the office by the "), noted(7, "slipway door"), r(".")),
      p(r(LINES[8] ?? "")),
    ].join(""),
  );
  withComments(f, note(7, TOBIN, "Which door is this?", "1A2B3C02"));
  return f;
};

/** Cosima: a deletion (P9), an insertion (P1, beside Isolde's deletion), a rewrite (P7, beside Isolde's comment), a comment (P9). */
const cosima = (): string => {
  const f = wordFile(
    "Rules (Cosima).docx",
    [
      p(
        r("The Kittiwake Rowing Club "),
        ins(31, COSIMA, "always "),
        r("meets on the first Monday of each month."),
      ),
      p(r(LINES[1] ?? "")),
      p(r(LINES[2] ?? "")),
      p(r(LINES[3] ?? "")),
      p(r(LINES[4] ?? "")),
      p(r(LINES[5] ?? "")),
      p(
        r("The committee answers to "),
        del(32, COSIMA, "the members"),
        ins(33, COSIMA, "every member"),
        r(" at the spring meeting."),
      ),
      p(r(LINES[7] ?? "")),
      p(r("Juniors row only with a "), noted(9, "coach"), del(34, COSIMA, " on the bank"), r(".")),
    ].join(""),
  );
  withComments(f, note(9, COSIMA, "Name the coaches here.", "1A2B3C03"));
  return f;
};

/** The w:ins and w:del elements of one author, each as kind and words. */
function marked(xml: string, who: string): string[] {
  const out: string[] = [];
  for (const m of xml.matchAll(/<w:(ins|del) w:id="\d+" ([^>]*)>([\s\S]*?)<\/w:\1>/gu))
    if (m[2] === who)
      out.push(
        `${m[1]} ${[...(m[3] ?? "").matchAll(/<w:(?:t|delText)[^>]*>([^<]*)</gu)].map((t) => t[1]).join("")}`,
      );
  return out;
}

/** The body's own lines, without ↳ lines and without their anchors, which a new layout mints anew. */
const words = (lines: readonly string[]): string[] =>
  lines
    .filter((l) => l.trim() !== "" && !/^\s*↳ /u.test(l))
    .map((l) => l.replace(/^\{[^}]*\}\s*/u, ""));

describe("ao bring, three reviewers' copies", () => {
  it("brings each change under its reviewer's name and date, with the extent the copy gives it", async () => {
    const file = wordFile("Rules.docx", BASE);
    const brought = await runAo(["bring", file, isolde(), tobin(), cosima()], {});
    expect(brought.exit, brought.text).toBe(0);
    expect(brought.text).toContain("- Rules (Isolde).docx: Isolde Varnham 4 changes, 1 comment");
    expect(brought.text).toContain("- Rules (Tobin).docx: Tobin Oakhurst 4 changes, 1 comment");
    expect(brought.text).toContain("- Rules (Cosima).docx: Cosima Treloar 4 changes, 1 comment");
    expect(brought.text).not.toContain("Not brought as it stood");
    expect(brought.text).toContain("Rules.docx now holds 12 pending changes");
    const xml = mainXml(file);
    expect(marked(xml, ISOLDE)).toEqual([
      "del  of each month",
      "ins annual ",
      `del ${LINES[2]}`,
      `ins ${REWRITE}`,
    ]);
    expect(marked(xml, TOBIN)).toEqual([
      "del once a season ",
      "ins  and after it lands",
      "del north wall",
      "ins boathouse door",
    ]);
    expect(marked(xml, COSIMA)).toEqual([
      "ins always ",
      "del the members",
      "ins every member",
      "del  on the bank",
    ]);
    const notes = mainXml(file, "/word/comments.xml");
    expect(notes).toContain(`${ISOLDE}`);
    expect(notes).toContain("Which door is this?");
    const lines = bodyLines(file);
    expect(lines).toEqual(
      expect.arrayContaining([
        expect.stringMatching(
          /↳ comment #\d by Isolde Varnham on "spring meeting": Should this be the autumn meeting\?$/u,
        ),
        expect.stringMatching(
          /↳ comment #\d by Tobin Oakhurst on "slipway door": Which door is this\?$/u,
        ),
        expect.stringMatching(
          /↳ comment #\d by Cosima Treloar on "coach": Name the coaches here\.$/u,
        ),
      ]),
    );
    for (const who of ["Isolde Varnham", "Tobin Oakhurst", "Cosima Treloar"])
      expect(lines.filter((l) => l.includes(`↳ pending`) && l.includes(`by ${who},`))).toHaveLength(
        4,
      );
  });

  it("rejecting all it brought gives the file back, and accepting all gives every reviewer's words", async () => {
    const file = wordFile("Rules.docx", BASE);
    await runAo(["open", file], {});
    const before = words(bodyLines(file));
    const brought = await runAo(["bring", file, isolde(), tobin(), cosima()], {});
    expect(brought.exit, brought.text).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*)↳ pending /u, "$1↳ reject ")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(words(bodyLines(file))).toEqual(before);
    expect(mainXml(file)).not.toMatch(/<w:(ins|del) /u);
    await runAo(["undo", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace(/^(\s*)↳ pending /u, "$1↳ accept ")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const after = words(bodyLines(file)).join("\n");
    for (const now of [
      "The Kittiwake Rowing Club always meets on the first Monday.",
      "Members pay the annual fee of forty pounds a year.",
      REWRITE,
      "Guests may row with a member beside them.",
      "Every crew signs the river log before it launches and after it lands.",
      "Oars are kept in the rack by the boathouse door.",
      "The committee answers to every member at the spring meeting.",
      "Juniors row only with a coach.",
    ])
      expect(after).toContain(now);
  });

  it("ao undo takes the bring back", async () => {
    const file = wordFile("Rules.docx", BASE);
    const was = readFileSync(file);
    const brought = await runAo(["bring", file, isolde(), tobin(), cosima()], {});
    expect(brought.exit, brought.text).toBe(0);
    const undone = await runAo(["undo", file], {});
    expect(undone.exit).toBe(0);
    expect(Buffer.compare(readFileSync(file), was)).toBe(0);
  });
});
