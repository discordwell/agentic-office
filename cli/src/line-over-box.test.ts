// A paragraph that holds a text box shows on two lines: its words, and the box's ⟦text box: …⟧ under them. In the file
// nothing stands between the two, so a line typed there goes under the paragraph, after the box's line, and the receipt
// says so, where the save was refused as its own fault; and a line refused there holds back no other.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const inBox = (words: string, id: number): string => boxRun(p(r(words)), id);
const BODY = [
  p(r("Mill notes.")),
  p(r("Box line."), inBox("Mind the step.", 21), inBox("Closed on Monday.", 22)),
  p(r("The old wheel turns slowly.")),
].join("");
const STEP = '⟦text box: "Mind the step."⟧';
const MONDAY = '⟦text box: "Closed on Monday."⟧';

const unanchored = (l: string): string => l.replace(/^\{[^}]*\} ?/u, "");
const lines = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => l !== "" && !/^\s*↳|⟦end of/u.test(l))
    .map(unanchored);
/** `typed` above the first line that has `words`. */
const above =
  (words: string, ...typed: readonly string[]) =>
  (ls: string[]): string[] =>
    ls.flatMap((l) => (l.includes(words) ? [...typed, l] : [l]));

async function saved(edit: (ls: string[]) => string[], ...flags: string[]) {
  const file = wordFile("Mill.docx", BODY);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(lines(file)).toEqual(["Mill notes.", "Box line.", STEP, MONDAY, "The old wheel turns slowly."]);
  editBody(file, edit);
  return { file, out: await runAo(["save", file, ...flags], {}) };
}

describe.each([["directly"], ["with changes tracked", "--track"]])("a save made %s", (_, ...flags) => {
  it("puts a line typed over the box's under the paragraph, and says so", async () => {
    const { file, out } = await saved(above(STEP, "Bring gloves."), ...flags);
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain("the line stands after the ⟦…⟧ line you wrote it above");
    expect(lines(file)).toEqual([
      "Mill notes.",
      "Box line.",
      STEP,
      MONDAY,
      "Bring gloves.",
      "The old wheel turns slowly.",
    ]);
    expect(mainXml(file).match(/<w:txbxContent>/gu)).toHaveLength(2);
  });

  it("puts a heading, a list and a table typed between two boxes there, in their order", async () => {
    const typed = ["# Rules", "- Bring gloves.", "- Bring boots.", "| Day | Hour |", "| Friday | 9 |"];
    const { file, out } = await saved(above(MONDAY, ...typed), ...flags);
    expect(out.exit, out.text).toBe(0);
    const now = lines(file);
    expect(now.slice(1, 7).map((l) => l.replace("⟨•⟩ ", ""))).toEqual([
      "Box line.",
      STEP,
      MONDAY,
      "# Rules",
      "- Bring gloves.",
      "- Bring boots.",
    ]);
    expect(now[7]).toContain("⟦table · 2 rows × 2 columns");
    expect(now.at(-1)).toBe("The old wheel turns slowly.");
  });

  it("holds back a line refused there with the one typed under it, and saves the rest", async () => {
    const edit = above(STEP, "[No Such Style] Bring gloves.", "Bring boots.");
    const { file, out } = await saved(
      (ls) => edit(ls).map((l) => l.replace("slowly", "fast")),
      ...flags,
    );
    expect(out.exit, out.text).toBe(1);
    expect(out.text).not.toContain("the save's fault");
    expect(out.text).toMatch(/also left as you wrote them[^\n]*: body\.md line \d+$/mu);
    expect(lines(file)).toContain("The old wheel turns fast.");
    expect(lines(file).slice(1, 6)).toEqual([
      "Box line.",
      "[No Such Style] Bring gloves.",
      "Bring boots.",
      STEP,
      MONDAY,
    ]);
    editBody(file, (ls) => ls.map((l) => l.replace("[No Such Style] ", "")));
    const next = await runAo(["save", file, ...flags], {});
    expect(next.exit, next.text).toBe(0);
    expect(lines(file).slice(1, 6)).toEqual([
      "Box line.",
      STEP,
      MONDAY,
      "Bring gloves.",
      "Bring boots.",
    ]);
  });
});

it("a line moved over the box's goes under the paragraph too", async () => {
  const { file, out } = await saved((ls) => {
    const at = ls.findIndex((l) => l.includes("Mill notes"));
    return above(STEP, ls[at] ?? "")(ls.filter((_, k) => k !== at));
  });
  expect(out.exit, out.text).toBe(0);
  expect(lines(file)).toEqual(["Box line.", STEP, MONDAY, "Mill notes.", "The old wheel turns slowly."]);
});
