// A cross-reference typed where the document has none, on a new line or among new words, ⟦field REF: "5.1"⟧: a live
// reference to the one clause or heading so numbered once the save is written, and plain words where there is none.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { line, pierRules, refsLead, refsShown } from "./testing/numbered-refs.ts";
import { run } from "./testing/toc.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const token = (shown: string): string => `⟦field REF: "${shown}"⟧`;
const words = (l: string): string => l.replace(/^\{\w+\} /u, "").replace(/⟨[^⟩]*⟩ /u, "");
const indexOf = (lines: readonly string[], part: string): number => {
  const at = lines.findIndex((l) => l.includes(part));
  expect(at, part).toBeGreaterThanOrEqual(0);
  return at;
};
/** A new line of this text under the first that holds `part`, of its kind. */
const under =
  (part: string, text: string) =>
  (lines: string[]): string[] => {
    const at = indexOf(lines, part);
    const like = words(lines[at] ?? "");
    return lines.toSpliced(at + 1, 0, like.replace(/[A-Z].*$/u, () => text));
  };
const edited =
  (part: string, from: string, to: string) =>
  (lines: string[]): string[] => {
    const at = indexOf(lines, part);
    expect(lines[at]).toContain(from);
    return lines.with(at, (lines[at] ?? "").replace(from, () => to));
  };
/** A clause "Dogs" before "Swimming", which moves every later number one up. */
const dogs = (lines: string[]): string[] => {
  const at = indexOf(lines, "Swimming");
  return lines.toSpliced(at, 0, words(lines[at] ?? "").replace("Swimming", "Dogs"));
};
/** The words the bookmark holds that reference `k` leads to. */
function heldBy(file: string, k: number): string {
  const xml = mainXml(file);
  const name = refsLead(file).at(k) ?? "";
  const [, id] = new RegExp(`<w:bookmarkStart w:id="(\\d+)" w:name="${name}"/>`, "u").exec(xml) ?? [];
  const held = xml.slice(xml.indexOf(`w:name="${name}"/>`), xml.indexOf(`<w:bookmarkEnd w:id="${id}"/>`));
  return [...held.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
}

async function save(
  file: string,
  track: readonly string[],
  ...edits: readonly ((lines: string[]) => string[])[]
): Promise<{ readonly exit: number; readonly text: string }> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  for (const edit of edits) editBody(file, edit);
  return runAo(["save", file, ...track], {});
}
const reads = (file: string, end: string): boolean => bodyLines(file).some((l) => l.endsWith(end));

for (const track of [[], ["--track"]] as const) {
  const how = track.length === 0 ? "" : ", tracked";
  describe(`a reference typed anew${how}`, () => {
    it("on a new line leads to the clause of that number, with or without a bookmark", async () => {
      const file = pierRules();
      const text = `Rods are kept as clauses ${token("4.1")} and ${token("5")} say.`;
      const saved = await save(file, track, under("A boat is tied", text));
      expect(saved.exit, saved.text).toBe(0);
      expect(reads(file, text)).toBe(true);
      expect(refsShown(file)).toEqual(["3", "4", "4.1", "5", "4", "3.1(b)", "3"]);
      expect(heldBy(file, 2)).toBe("The lamps are lit at dusk.");
      expect(refsLead(file)[3]).toBe("_Ref105");
      expect(saved.text).toContain('its "4.1" is a live reference to "4.1 The lamps are lit at dusk." now');
    });

    it("among a line's new words is live, and the line keeps its other references", async () => {
      const file = pierRules();
      const saved = await save(
        file,
        track,
        edited("A fee is due", " asks.", ` asks and clause ${token("2.1")} allows.`),
        edited("A boat is tied", "both ends", `both ends, see clause ${token("5")}`),
      );
      expect(saved.exit, saved.text).toBe(0);
      expect(reads(file, `A fee is due as clause ${token("3")} asks and clause ${token("2.1")} allows.`)).toBe(true);
      expect(refsLead(file)[2]).toBe("_Ref105");
      expect(refsLead(file).at(-2)).toBe("_Ref103");
      expect(heldBy(file, -1)).toMatch(/^No one swims at night/u);
    });

    it("typed over a number that stood as words makes that number live", async () => {
      const file = pierRules(line(run("Lamps are as clause 5 says.")));
      const saved = await save(file, track, edited("Lamps are", "5", token("5")));
      expect(saved.exit, saved.text).toBe(0);
      expect(reads(file, `Lamps are as clause ${token("5")} says.`)).toBe(true);
      expect(refsLead(file).at(-1)).toBe("_Ref105");
    });

    it("reads the numbers as the save leaves them", async () => {
      const file = pierRules();
      const text = `Rods are kept as clause ${token("5.1")} says.`;
      const saved = await save(file, track, under("A boat is tied", text), dogs);
      expect(saved.exit, saved.text).toBe(0);
      expect(refsShown(file)).toEqual(["4", "5", "5.1", "5", "4.1(b)", "4"]);
      expect(heldBy(file, 2)).toBe("The lamps are lit at dusk.");
      expect(saved.text).toContain("now, which was 4.1 before this save");
    });

    it("that copies another is led by its number where the agent typed the new numbers over the others", async () => {
      const file = pierRules();
      const renumbered = (lines: string[]): string[] =>
        lines.map((l) => l.replace(/(REF: ")(\d)/gu, (_, a: string, n: string) => `${a}${Number(n) + 1}`));
      const text = `Rods are kept as clause ${token("4")} says.`;
      const saved = await save(file, track, renumbered, under("A boat is tied", text), dogs);
      expect(saved.exit, saved.text).toBe(0);
      expect(refsShown(file)).toEqual(["4", "5", "4", "5", "4.1(b)", "4"]);
      expect(refsLead(file)).toEqual(["_Ref103", "_Ref104", "_Ref103", "_Ref104", "_Ref131", "_Ref103"]);
    });

    it("stays the words it shows where no clause has the number, and the rest is written", async () => {
      const file = pierRules();
      const saved = await save(file, track, under("A boat is tied", `See clauses ${token("44")} and ${token("5")}.`));
      expect(saved.exit, saved.text).toBe(1);
      expect(saved.text).toContain(`${token("44")} was not written, as no clause or heading is numbered 44`);
      expect(saved.text).toContain('"44" stands there as words');
      expect(reads(file, `See clauses 44 and ${token("5")}.`)).toBe(true);
    });

    it("in a new table's cells and a new row's is live", async () => {
      const file = pierRules();
      const table = (lines: string[]): string[] => [...lines.slice(0, -1), "", "| Rule | Clause |", `| Lamps | See ${token("4.1")} |`, "", ...lines.slice(-1)];
      const saved = await save(file, track, table);
      expect(saved.exit, saved.text).toBe(0);
      expect(reads(file, `| Lamps | See ${token("4.1")} |`)).toBe(true);
      expect(heldBy(file, -1)).toBe("The lamps are lit at dusk.");
      const row = under("| Lamps", "");
      editBody(file, (lines) => row(lines).map((l) => (l === "| " ? `| Fees | ${token("5.1")} and ${token("5")} |` : l)));
      const more = await runAo(["save", file, ...track], {});
      expect(more.exit, more.text).toBe(0);
      expect(reads(file, `| Fees | ${token("5.1")} and ${token("5")} |`)).toBe(true);
      expect(refsLead(file).at(-1)).toBe("_Ref105");
    });

    it("on a moved line goes with it, and no other line moves", async () => {
      const file = pierRules();
      const moved = (lines: string[]): string[] => {
        const at = indexOf(lines, "The lamps are lit");
        const now = (lines[at] ?? "").replace("at dusk", `at dusk, as clause ${token("5.1")} asks`);
        return lines.toSpliced(at, 1).toSpliced(indexOf(lines, "A boat is tied") + 1, 0, now);
      };
      const saved = await save(file, track, moved);
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text.match(/: moved "/gu)).toHaveLength(1);
      expect(reads(file, `The lamps are lit at dusk, as clause ${token("5.1")} asks.`)).toBe(true);
      expect(heldBy(file, 2)).toMatch(/^A fee is due/u);
    });

    it("in the words of a comment typed with it keeps the comment on them", async () => {
      const file = pierRules();
      const said = `clause ${token("5.1")} in full`;
      const noted = (lines: string[]): string[] =>
        lines.toSpliced(indexOf(lines, "Rods go by") + 1, 0, `↳ comment on "${said}": Is this right?`);
      const saved = await save(file, track, under("A boat is tied", `Rods go by ${said}.`), noted);
      expect(saved.exit, saved.text).toBe(0);
      expect(bodyLines(file).some((l) => l.includes(`on "${said}": Is this right?`))).toBe(true);
    });
  });
}
