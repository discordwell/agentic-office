// ao check on typed numbers that stand under a heading the change numbered anew and still count from its old number.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TEXT = "Ask at the desk when something is not clear.";
/** A handbook of headings, "# 1. Keys" and "## 1.1 Lost keys", each over a line of text, and of plain lines. */
const handbook = (...lines: readonly string[]): string =>
  wordFile(
    "Loft handbook.docx",
    lines
      .map((l) => {
        const [, marks, words = l] = /^(#+) (.*)$/u.exec(l) ?? [];
        return marks === undefined ? para(l) : para(words).replace("<w:p>", `<w:p><w:pPr><w:pStyle w:val="Heading${marks.length}"/></w:pPr>`) + para(TEXT);
      })
      .join(""),
  );
async function left(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("still count"));
}

const KEYS = ["# 1. Keys", "## 1.1 Who has one", "## 1.2 Lost keys"];
const PUMP = ["# 2. Pump", "## 2.1 Starting it", "## 2.2 Stopping it"];
const LIGHTS = ["# 3. Lights", "## 3.1 By day", "## 3.2 By night", "## 3.3 Bulbs"];

it("names the numbers left under a heading that a section put in or taken out before it gave another", async () => {
  const was = handbook(...KEYS, ...PUMP, ...LIGHTS);
  expect(await left(handbook(...KEYS, "# 2. Lights", ...LIGHTS.slice(1)), was)).toEqual([
    '- the heading "2. Lights": its number was 3 before, and what stands under it still counts from there: "3.1 By day", "3.2 By night" and 1 more. Number them 2.1, 2.2 and so on, and what the text refers to by those numbers.',
  ]);
  expect(await left(handbook(...KEYS, "# 2. Doors", "# 3. Pump", "## 3.1 Starting it", "## 2.2 Stopping it", "# 4. Lights", "## 4.1 By day", "## 4.2 By night", "## 4.3 Bulbs"), was)).toEqual([
    '- the heading "3. Pump": its number was 2 before, and what stands under it still counts from there: "2.2 Stopping it". Number it 3.2, and what the text refers to by that number.',
  ]);
  expect(await left(handbook(...KEYS, "# 2. Lights", "## 2.1 By day", "## 2.2 By night", "## 2.3 Bulbs"), was)).toEqual([]);
});

it("names those of a lettered appendix, and the clauses of a contract that are plain lines", async () => {
  const [prices, points] = [["## C1 Oil", "## C2 Filters"], ["4.1 Either side may end this on thirty days' notice.", "4.2 The boat comes back on that day."]];
  expect(await left(handbook(...KEYS, "# Appendix A: Phones", "# Appendix B: Prices", ...prices), handbook(...KEYS, "# Appendix A: Phones", "# Appendix B: Old pump", "# Appendix C: Prices", ...prices))).toEqual([
    '- the heading "Appendix B: Prices": its number was C before, and what stands under it still counts from there: "C1 Oil" and "C2 Filters". Number them B1 and B2, and what the text refers to by those numbers.',
  ]);
  const were = ["# 3. Care", "3.1 The hirer keeps the boat dry.", "3.2 The hirer lends it to nobody."];
  expect(await left(handbook(...were, "# 4. Insurance", "4.1 The club insures the boat.", "# 5. Ending it", ...points), handbook(...were, "# 4. Ending it", ...points))).toEqual([
    expect.stringMatching(/^- the heading "5\. Ending it": its number was 4 before, .* Number them 5\.1 and 5\.2, /u),
  ]);
});

it("says nothing of a line that begins with a measure, nor of numbers that never went with their heading", async () => {
  const measured = ["2.5 litres of oil go in.", "2.1 metres is the most it lifts."];
  expect(await left(handbook(...KEYS, "# 2. Doors", "# 3. Pump", ...measured), handbook(...KEYS, "# 2. Pump", ...measured))).toEqual([]);
  expect(await left(handbook(...KEYS, "# 2. Doors", "# 3. Pump", "## 7.1 Oil", "## 7.2 Belts"), handbook(...KEYS, "# 2. Pump", "## 7.1 Oil", "## 7.2 Belts"))).toEqual([]);
});
