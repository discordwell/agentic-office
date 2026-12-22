// A reject of a reviewer's change of whole lines, with the lines typed as they should stand afterwards: a deleted
// paragraph written again as a line, a new one's line taken out, two lines he parted written as one, a line he moved
// written at its old place. The reject does each itself, so the save writes it once. Lines that say something else
// besides wait with their reject, with what to write, and the save's other lines are written.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { decided, par, run } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BY = 'w:author="Odo Pelt" w:date="2026-03-02T08:00:00Z"';
type Kind = "ins" | "del" | "moveFrom" | "moveTo";
let id = 90;
/** A paragraph's mark put in or taken out by Odo Pelt, over the runs `inner`. */
const marked = (kind: Kind, inner: string): string =>
  `<w:p><w:pPr><w:rPr><w:${kind} w:id="${id++}" ${BY}/></w:rPr></w:pPr>${inner}</w:p>`;
const struck = (words: string): string =>
  `<w:del w:id="${id++}" ${BY}>${run(words).replaceAll("w:t", "w:delText")}</w:del>`;
const put = (words: string): string => `<w:ins w:id="${id++}" ${BY}>${run(words)}</w:ins>`;
const half = (kind: "moveFrom" | "moveTo", words: string): string => {
  const range = id++;
  return `<w:${kind}RangeStart w:id="${range}" ${BY} w:name="move1"/><w:${kind} w:id="${id++}" ${BY}>${run(words)}</w:${kind}><w:${kind}RangeEnd w:id="${range}"/>`;
};

const PAY = "Pay at the hut.";
const BELL = "Ring the bell.";
const STEP = "Mind the step.";
const fileOf = (...blocks: string[]): string =>
  wordFile("Lock.docx", [par(run("Open all year.")), ...blocks, par(run("Water is free."))].join(""));
/** Each paragraph's words, as the file reads once every change left in it is decided so. */
const linesOf = (file: string, how: "accept" | "reject"): string[] =>
  [...decided(file, how).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)]
    .map(([p]) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""))
    .slice(1, -1);

const at = (lines: readonly string[], words: string): number =>
  lines.findIndex((l) => l.includes(words) && !l.includes("↳"));
const over =
  (words: string, ...typed: string[]) =>
  (lines: string[]): string[] =>
    lines.toSpliced(at(lines, words), 0, ...typed);
const without =
  (words: string) =>
  (lines: string[]): string[] =>
    lines.toSpliced(at(lines, words), 1);
const typedOver =
  (words: string, typed: string) =>
  (lines: string[]): string[] =>
    lines.map((l, k) => (k === at(lines, words) ? l.replace(words, typed) : l));

/** The file saved with a reject on each ↳ line and the edits made. */
async function saved(file: string, flags: readonly string[], ...edits: ((lines: string[]) => string[])[]) {
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    edits.reduce((ls, e) => e(ls), lines.map((l) => (l.includes("↳") ? l.replace("pending", "reject") : l))),
  );
  return runAo(["save", file, ...flags, "--author", "Bea Lunt"], {});
}

const gone = (): string => fileOf(marked("del", struck(PAY)), par(run(BELL)));
const parted = (): string => fileOf(marked("ins", run(`${PAY} `)), par(run(BELL)));

describe.each(SAVES)("rejected and saved $how", ({ flags }) => {
  it.each<[string, () => string, ((lines: string[]) => string[])[], string[]]>([
    ["a deleted paragraph written again", gone, [over(BELL, PAY)], [PAY, BELL]],
    ["a deleted paragraph written again as an item", gone, [over(BELL, `- ${PAY}`)], [PAY, BELL]],
    [
      "one of two deleted paragraphs written again",
      () => fileOf(marked("del", struck(PAY)), marked("del", struck(STEP)), par(run(BELL))),
      [over(BELL, PAY)],
      [PAY, STEP, BELL],
    ],
    [
      "a new paragraph's line taken out",
      () => fileOf(marked("ins", put(PAY)), par(run(BELL))),
      [without(PAY)],
      [BELL],
    ],
    [
      "two parted lines written as one",
      parted,
      [without(BELL), typedOver(`${PAY} `, `${PAY} ${BELL}`)],
      [`${PAY} ${BELL}`],
    ],
    [
      "three parted lines written as one",
      () => fileOf(marked("ins", run(`${PAY} `)), marked("ins", run(`${STEP} `)), par(run(BELL))),
      [without(BELL), without(STEP), typedOver(`${PAY} `, `${PAY} ${STEP} ${BELL}`)],
      [`${PAY} ${STEP} ${BELL}`],
    ],
    [
      "a moved line written at its old place without its anchor",
      () =>
        fileOf(
          par(run(PAY)),
          marked("moveFrom", half("moveFrom", STEP)),
          par(run(BELL)),
          marked("moveTo", half("moveTo", STEP)),
          par(run("Then leave.")),
        ),
      [without(STEP), over(BELL, STEP)],
      [PAY, STEP, BELL, "Then leave."],
    ],
  ])("%s stands once", async (_, make, edits, want) => {
    const file = make();
    const out = await saved(file, flags, ...edits);
    expect(out.exit, out.text).toBe(0);
    expect(linesOf(file, "accept")).toEqual(want);
    expect(mainXml(file)).not.toContain('w:author="Odo Pelt"');
    expect((await runAo(["save", file], {})).text).toContain("Nothing to save");
  });

  it.each<[string, () => string, ((lines: string[]) => string[])[], string]>([
    [
      "a deleted paragraph written again with another word",
      gone,
      [over(BELL, "Pay at the small hut.")],
      `The reject puts "${PAY}" back here as a line of its own`,
    ],
    [
      "two parted lines written as one with another word",
      parted,
      [without(BELL), typedOver(`${PAY} `, `${PAY} Ring the small bell.`)],
      `so it runs on into "${BELL}", the line your save takes out`,
    ],
    ["the second of two parted lines taken out", parted, [without(BELL)], `so it runs on into "${BELL}"`],
    [
      "words moved to another line written again at their old place",
      () =>
        fileOf(
          par(run("Pay "), half("moveFrom", "gladly "), run("at the hut.")),
          par(run("Ring "), half("moveTo", "gladly "), run("the bell.")),
        ),
      [typedOver("Pay at", "Pay gladly at")],
      'The reject puts "gladly" back at its old place itself',
    ],
  ])("%s waits with its reject, and the rest is written", async (_, make, edits, why) => {
    const file = make();
    const before = linesOf(file, "accept");
    const out = await saved(file, flags, ...edits, typedOver("Water is", "Water and ice are"));
    expect(out.exit).toBe(1);
    expect(out.text).toContain(why);
    expect(linesOf(file, "accept")).toEqual(before);
    expect(mainXml(file)).toContain("ice");
    expect(bodyLines(file).some((l) => l.includes("↳ reject"))).toBe(true);
  });

  it("a new line under a deleted paragraph written again goes in with the next save, under it", async () => {
    const file = gone();
    const out = await saved(file, flags, over(BELL, PAY, "Bring coins only."));
    expect(out.exit).toBe(1);
    expect(out.text).toContain(`This line goes under "${PAY}", which the reject puts back in this save`);
    expect(linesOf(file, "accept")).toEqual([PAY, BELL]);
    const again = await runAo(["save", file, ...flags], {});
    expect(again.exit, again.text).toBe(0);
    expect(linesOf(file, "accept")).toEqual([PAY, "Bring coins only.", BELL]);
  });
});
