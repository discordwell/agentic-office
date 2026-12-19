// A table row deleted whose cell holds a table in whose cell another author's insertion is pending, with her ↳ line
// turned to reject or accept in the same save: the save decides her insertion first and deletes the row, directly or
// tracked, and names nothing left to write.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { ins, marks, p, r } from "./testing/pond.ts";
import { para, small, table } from "./testing/nested.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const RESSA = 'w:author="Ressa Kolb" w:date="2026-11-24T15:00:00Z"';
/** A table of glazes whose Monday cell ends with Ressa Kolb's pending insertion. */
const GLAZES = table(
  [
    [para("Day"), para("Glaze")],
    [para("Monday"), p(r("Celadon"), ins(9, RESSA, " and ash"))],
  ],
  1400,
);
const BODY = [
  para("Each bench has its own glazes."),
  table(
    [
      [para("Bench A"), para("Bench B")],
      [GLAZES + para("Aprons hang by the door."), small([["Day"], ["Friday"]]) + para("Sweep at five.")],
    ],
    4500,
  ),
  para("The studio shuts in August."),
].join("");

const isArrow = (l: string): boolean => /^\s*↳/u.test(l);
const isNested = (l: string): boolean => /^\{[0-9a-z]{6}\} {2,}/u.test(l);
/** The row line holding "Aprons" and the lines of its tables taken out, her ↳ line kept turned to `choice`. */
const rowGone =
  (choice: "reject" | "accept") =>
  (ls: string[]): string[] => {
    const at = ls.findIndex((l) => !isArrow(l) && l.includes("Aprons hang"));
    let end = at + 1;
    while (end < ls.length && (isArrow(ls[end] ?? "") || isNested(ls[end] ?? ""))) end++;
    const hers = ls
      .slice(at + 1, end)
      .filter((l) => isArrow(l) && l.includes("Ressa Kolb"))
      .map((l) => l.replace("↳ pending ", `↳ ${choice} `));
    return [...ls.slice(0, at), ...hers, ...ls.slice(end)];
  };
/** The main part's words once every change is accepted. */
const accepted = (file: string): string =>
  mainXml(file)
    .replace(/<w:del [^>]*>[\s\S]*?<\/w:del>/gu, "")
    .replace(/<[^>]+>/gu, "")
    .trim();

describe("a row deleted whose cell's table holds her pending insertion, her ↳ line deciding it", () => {
  it.each([
    ["directly", "reject", false],
    ["directly", "accept", false],
    ["tracked", "reject", true],
  ] as const)("%s, with %s: one save decides it and deletes the row", async (_, choice, track) => {
    const file = wordFile("Glazes.docx", BODY);
    const mode = track ? ["--track"] : [];
    expect((await runAo(["open", file, ...mode], {})).exit).toBe(0);
    editBody(file, rowGone(choice));
    const saved = await runAo(["save", file, ...mode], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain(`${choice}ed rev:9, insertion by Ressa Kolb`);
    expect(saved.text).toContain('deleted "Aprons hang by the door. | Sweep at five."');
    expect(saved.text).not.toContain("Not written");
    expect(marks(mainXml(file)).filter((m) => m.includes("Ressa Kolb"))).toEqual([]);
    expect(accepted(file)).toBe("Each bench has its own glazes.Bench ABench BThe studio shuts in August.");
    if (!track) expect(marks(mainXml(file))).toEqual([]);
  });
});
