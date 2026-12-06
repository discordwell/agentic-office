// A tab's own face, as Word draws it: a highlighted tab shows its highlight where the words beside it show none, and a
// line that no longer shows it clears it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** Each run of the main part: a run's tag may hold attributes, and w:rPr is no run. */
const RUNS = /<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>).)*?<\/w:r>/gu;
const LIT = '<w:highlight w:val="yellow"/>';
/** A run Word draws highlighted: a highlight other than none. */
const LIT_RUN = /<w:highlight w:val="(?!none")/u;
const run = (inner: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}${inner}</w:r>`;
const t = (s: string): string => `<w:t xml:space="preserve">${s}</w:t>`;
const para = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const BODY = [
  para(run(t("Fee")), run("<w:tab/>", LIT), run(t("$900 per year"))),
  para(run(t("Term")), run("<w:tab/>"), run(t("Two years"))),
  para(run(`${t("Start")}<w:tab/>${t("June")}`, LIT)),
  para(run(t("Lead"), LIT), run("<w:tab/>"), run(t("Note"), LIT)),
].join("");

/** Each run of the main part that holds a tab, and whether it is highlighted. */
const tabRuns = (file: string): boolean[] =>
  [...mainXml(file).matchAll(RUNS)]
    .filter((m) => m[0].includes("<w:tab/>"))
    .map((m) => LIT_RUN.test(m[0]));

/** The words of each highlighted run of the main part, a tab as ⇥. */
const litRuns = (file: string): string[] =>
  [...mainXml(file).matchAll(RUNS)]
    .filter((m) => LIT_RUN.test(m[0]))
    .map((m) => m[0].replace(/<w:tab\/>/gu, "⇥").replace(/<[^>]+>/gu, ""));

describe("a tab's face", () => {
  it("shows a tab's own highlight, and none on a plain tab between highlighted words", async () => {
    const file = wordFile("Fees.docx", BODY);
    await runAo(["open", file], {});
    const lines = bodyLines(file);
    expect(lines.find((l) => l.includes("Fee"))).toMatch(
      /Fee\[⇥\]\{highlight yellow\}\$900 per year$/u,
    );
    expect(lines.find((l) => l.includes("Term"))).toMatch(/Term⇥Two years$/u);
    expect(lines.find((l) => l.includes("Start"))).toMatch(/\[Start⇥June\]\{highlight yellow\}$/u);
    expect(lines.find((l) => l.includes("Lead"))).toMatch(
      /\[Lead\]\{highlight yellow\}⇥\[Note\]\{highlight yellow\}$/u,
    );
  });

  it("clears a tab's highlight the line no longer shows, and sets one it now shows", async () => {
    const file = wordFile("Fees.docx", BODY);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace("Fee[⇥]{highlight yellow}$900", "Fee⇥$900")
          .replace("Term⇥Two", "Term[⇥]{highlight yellow}Two")
          .replace(
            "[Start⇥June]{highlight yellow}",
            "[Start]{highlight yellow}⇥[June]{highlight yellow}",
          ),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    // Fee's tab plain, Term's lit, Start's plain beside its lit words, Lead's plain as it was.
    expect(tabRuns(file)).toEqual([false, true, false, false]);
    expect(litRuns(file).filter((w) => w !== "⇥")).toEqual(["Start", "June", "Lead", "Note"]);
    const again = await reopenedLines(file);
    expect(again.find((l) => l.includes("Fee"))).toMatch(/Fee⇥\$900 per year$/u);
    expect(again.find((l) => l.includes("Term"))).toMatch(
      /Term\[⇥\]\{highlight yellow\}Two years$/u,
    );
  });

  it("leaves a tab's highlight as it is on a line edited elsewhere", async () => {
    const file = wordFile("Fees.docx", BODY);
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.map((l) => l.replace("$900 per year", "$950 per year")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(tabRuns(file)).toEqual([true, false, true, false]);
  });
});
