// A paragraph that holds another author's pending insertion, moved by a save that writes directly. A move would take
// their words out of their change undecided, so the save does not move the line while their ↳ line is pending, and
// says so; with that ↳ line turned to accept, the words are the save's and the line moves.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { ins, marks, p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const JUNO = 'w:author="Juno Fairlie" w:date="2026-11-26T11:00:00Z"';
const BODY = [
  p(r("Library rules.")),
  p(r("Return books by Friday."), ins(4, JUNO, " Late books pay a fee.")),
  p(r("Bags stay at the door.")),
  p(r("Ask the desk for help.")),
].join("");

const isArrow = (l: string): boolean => /^\s*↳/u.test(l);
/** The "Return books" line and its ↳ lines moved under the last paragraph, its ↳ line turned by `turn`. */
const moved =
  (turn: (l: string) => string) =>
  (ls: string[]): string[] => {
    const at = ls.findIndex((l) => !isArrow(l) && l.includes("Return books"));
    let end = at + 1;
    while (end < ls.length && isArrow(ls[end] ?? "")) end++;
    const lines = ls.slice(at, end).map((l) => (isArrow(l) ? turn(l) : l));
    const rest = [...ls.slice(0, at), ...ls.slice(end)];
    const to = rest.findIndex((l) => l.includes("Ask the desk"));
    return [...rest.slice(0, to + 1), ...lines, ...rest.slice(to + 1)];
  };
/** The body's paragraphs' words, in order. */
const words = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => m[0].replace(/<[^>]+>/gu, ""));

describe("a paragraph holding another author's pending insertion, moved directly", () => {
  it("with their ↳ line pending, is not moved, and the refusal says so and how to move it", async () => {
    const file = wordFile("Library.docx", BODY);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, moved((l) => l));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(1);
    expect(saved.text).not.toMatch(/clear/u);
    expect(saved.text).toContain("cannot move this line");
    expect(saved.text).toContain("Juno Fairlie's pending insertion");
    expect(saved.text).toContain('↳ accept insertion by Juno Fairlie, 2026-11-26: " Late books pay a fee."');
    expect(marks(mainXml(file))).toEqual([`ins Juno Fairlie 2026-11-26T11:00:00Z " Late books pay a fee."`]);
    expect(words(file)).toEqual([
      "Library rules.",
      "Return books by Friday. Late books pay a fee.",
      "Bags stay at the door.",
      "Ask the desk for help.",
    ]);
  });

  it("with their ↳ line turned to accept, moves the line with their words as the save's", async () => {
    const file = wordFile("Library.docx", BODY);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, moved((l) => l.replace("↳ pending ", "↳ accept ")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("accepted rev:4, insertion by Juno Fairlie");
    expect(marks(mainXml(file))).toEqual([]);
    expect(words(file)).toEqual([
      "Library rules.",
      "Bags stay at the door.",
      "Ask the desk for help.",
      "Return books by Friday. Late books pay a fee.",
    ]);
    expect(bodyLines(file).filter(isArrow)).toEqual([]);
  });
});
