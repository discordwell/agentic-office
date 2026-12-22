// A line that holds a pending change, moved in the save that decides the change. A rejected insertion's words go from
// the line at its new place, where they stayed as plain words or the save was refused as its own fault; the words of a
// pending deletion, which the line does not show, are never left in the line after the old place, where a direct move
// put them and a reject made them that line's own.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, ins, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const JUNO = 'w:author="Juno Fairlie" w:date="2026-11-26T11:00:00Z"';
const page = (...held: string[]): string =>
  [
    p(r("Mill notes.")),
    p(r("Bring gloves"), ...held, r(" on Friday.")),
    p(r("The old wheel turns slowly.")),
    p(r("Ask the miller for help.")),
  ].join("");
const INSERTED = page(ins(4, JUNO, " and a small saw"));
const DELETED = page(del(5, JUNO, " and a small saw"));
const REPLACED = page(del(5, JUNO, " and boots"), ins(6, JUNO, " and a hat"));

const isArrow = (l: string): boolean => /^\s*↳/u.test(l);
/** The "Bring gloves" line, with `edit` made in it, and its ↳ lines turned to `verb`, moved under the last line. */
const moved =
  (verb: string, edit: (l: string) => string = (l) => l) =>
  (ls: string[]): string[] => {
    const at = ls.findIndex((l) => !isArrow(l) && l.includes("Bring gloves"));
    let end = at + 1;
    while (end < ls.length && isArrow(ls[end] ?? "")) end++;
    const lines = ls
      .slice(at, end)
      .map((l) => (isArrow(l) ? l.replace("↳ pending ", `↳ ${verb} `) : edit(l)));
    const rest = [...ls.slice(0, at), ...ls.slice(end)];
    const to = rest.findIndex((l) => l.includes("Ask the miller"));
    return [...rest.slice(0, to + 1), ...lines, ...rest.slice(to + 1)];
  };
/** The body's lines as the folder shows them, their anchors out. */
const lines = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l.startsWith("{") && !isArrow(l))
    .map((l) => l.replace(/^\{[^}]*\} ?/u, ""));

async function saved(body: string, edit: (ls: string[]) => string[], ...flags: string[]) {
  const file = wordFile("Mill.docx", body);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  return { file, out: await runAo(["save", file, ...flags], {}) };
}
const MOVED = [
  "Mill notes.",
  "The old wheel turns slowly.",
  "Ask the miller for help.",
  "Bring gloves on Friday.",
];

describe.each([["directly"], ["with changes tracked", "--track"]])(
  "a line moved %s with the reject of an insertion in it",
  (_, ...flags) => {
    it("goes without the rejected words, left in the line as it showed them", async () => {
      const { file, out } = await saved(INSERTED, moved("reject"), ...flags);
      expect(out.exit, out.text).toBe(0);
      expect(lines(file)).toEqual(MOVED);
      expect(marks(mainXml(file)).join("\n")).not.toContain("Juno Fairlie");
      expect(mainXml(file)).not.toContain("small saw");
    });

    it("goes without them where the line was written so", async () => {
      const without = (l: string): string => l.replace(" and a small saw", "").replace("Friday", "Monday");
      const { file, out } = await saved(INSERTED, moved("reject", without), ...flags);
      expect(out.exit, out.text).toBe(0);
      expect(lines(file)).toEqual([...MOVED.slice(0, 3), "Bring gloves on Monday."]);
    });

    it("is refused with the line to write where it was edited and still has them", async () => {
      const edit = (l: string): string => l.replace("Friday", "Monday");
      const { file, out } = await saved(INSERTED, moved("reject", edit), ...flags);
      expect(out.exit, out.text).toBe(1);
      expect(out.text).toContain('the reject takes " and a small saw" out of it');
      expect(out.text).toMatch(/write instead: \{\w+\} Bring gloves on Monday\./u);
      editBody(file, (ls) =>
        ls.map((l) => (isArrow(l) ? l : l.replace(" and a small saw", ""))),
      );
      const next = await runAo(["save", file, ...flags], {});
      expect(next.exit, next.text).toBe(0);
      expect(lines(file)).toEqual([...MOVED.slice(0, 3), "Bring gloves on Monday."]);
    });

    it("is not moved with the reject of a deletion in it, whose words the old place would keep", async () => {
      const { file, out } = await saved(DELETED, moved("reject"), ...flags);
      expect(out.exit, out.text).toBe(1);
      expect(out.text).toContain('puts " and a small saw" back at the line\'s old place');
      expect(mainXml(file).match(/<w:delText[^>]*> and a small saw<\/w:delText>/gu)).toHaveLength(1);
    });
  },
);

describe("a line that holds a pending deletion, moved directly", () => {
  it("is not moved undecided, and the refusal names the ↳ line that moves it", async () => {
    const { file, out } = await saved(DELETED, moved("pending"));
    expect(out.exit, out.text).toBe(1);
    expect(out.text).toContain('Juno Fairlie\'s pending deletion (" and a small saw")');
    expect(out.text).toContain('↳ accept deletion by Juno Fairlie, 2026-11-26: " and a small saw"');
    editBody(file, (ls) => ls.map((l) => l.replace("↳ pending ", "↳ accept ")));
    const next = await runAo(["save", file], {});
    expect(next.exit, next.text).toBe(0);
    expect(lines(file)).toEqual(MOVED);
    expect(mainXml(file)).not.toContain("small saw");
  });

  it("with an insertion beside it, is refused once, both named", async () => {
    const { out } = await saved(REPLACED, moved("pending"));
    expect(out.exit, out.text).toBe(1);
    expect(out.text).toContain('pending deletion (" and boots") and pending insertion (" and a hat")');
    expect(out.text).toMatch(/↳ accept deletion by [^"]*" and boots" and ↳ accept insertion by [^"]*" and a hat"/u);
  });
});
