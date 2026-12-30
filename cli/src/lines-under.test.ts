// The ↳ lines under a line of a Word file's folder list its comments and pending changes: one that is typed over,
// taken out or typed in place of another is told, and the save ends with 1 where something typed is not in the file.
import { afterEach, expect, test } from "vitest";
import { commented, para, run, tracked, word } from "../../calls/src/testing/word.ts";
import { p, written } from "../../calls/src/testing/word-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { linesOn, openedOn, savedOn, type Edit } from "./testing/word-saved.ts";

afterEach(removeCopies);

const isUnder = (l: string): boolean => /^\s*↳ /u.test(l);
const add = (line: string): Edit => (ls) => ls.flatMap((l) => (isUnder(l) ? [l, line] : [l]));
const unders = (path: string): string[] => linesOn(path).filter(isUnder).map((l) => l.trim());
const NONE: Edit = (ls) => ls.filter((l) => !isUnder(l));

test("a ↳ line that a save cannot write ends it with 1 and is told, beside a line that is written too; one taken out comes back", async () => {
  const weir = word(para(run("The weir holds nine ") + tracked("ins", 7, "steel ") + run("boards in summer.")));
  const spring = written(["in summer", "in spring"]);
  const cases: readonly (readonly [Edit, number, string, boolean])[] = [
    [add('  ↳ pending deletion by Ann Teal: "nine"'), 1, "edit the words of the line it is about in a tracked save", false],
    [(l) => add("  ↳ answer to Tove: oak")(spring(l)), 1, "a save does not write this ↳ line, so it is not saved", true],
    [NONE, 1, "To accept the change, write ↳ accept", false],
    [(l) => NONE(spring(l)), 0, "put back in your files as the document has them", true],
  ];
  for (const [typed, exit, told, wrote] of cases) {
    const s = await savedOn(await openedOn(weir), typed);
    expect([s.exit, s.lines[0]?.includes("in spring"), s.lines.some((l) => l.includes("↳ pending insertion by Tove Berg"))], told).toEqual([exit, wrote, true]);
    expect(s.said).toContain(told);
  }
});

test("a ↳ line typed in place of the document's is the comment whose number it keeps, and those it does not name are taken out and told", async () => {
  const slip = word(para(commented(1, commented(2, run("The slipway"))) + run(" costs 40 a week.")), { comments: { 1: "Which slipway?", 2: "Ask the treasurer." } });
  const path = await openedOn(slip);
  expect(unders(path)).toHaveLength(2);
  const s = await savedOn(path, (l) => l.flatMap((x) => (!isUnder(x) ? [x] : x.includes("#2") ? [x.replace("treasurer", "harbour office")] : [])));
  expect(unders(path)).toEqual([expect.stringContaining("Ask the treasurer.")]);
  expect(s.said).toContain('your line has "harbour office." where the document has "treasurer."');
  expect(s.said).toContain('thread "Which slipway?" deleted');
});

test("one's own pending words typed over in the line and under it alike are written, and typed over under it alone they are told", async () => {
  const as = ["--track", "--author", "Ines Ode"];
  for (const [both, exit, told] of [[true, 0, /^Saved Rules\.docx: 1 change/u], [false, 1, /your line has "16" where the document has "9"/u]] as const) {
    const path = await openedOn(word(p("The slip opens on 2 May 2031.")), "Rules.docx", ...as);
    await savedOn(path, written(["on 2 May", "on 9 May"]), ...as);
    expect(unders(path).some((l) => /^↳ your pending insertion, .*"9"$/u.test(l))).toBe(true);
    const s = await savedOn(path, (ls) => ls.map((l) => (isUnder(l) ? l.replace(': "9"', ': "16"') : both ? l.replace("on 9 May", "on 16 May") : l)), ...as);
    expect([s.exit, s.said, s.lines[0]]).toEqual([exit, expect.stringMatching(told), `The slip opens on ${both ? 16 : 9} May 2031.`]);
  }
});
