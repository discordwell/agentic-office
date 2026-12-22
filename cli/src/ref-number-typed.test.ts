// The number typed over a live cross-reference's: the one its clause has once the save is written is right, another
// clause's leads the reference there, and one of no clause leaves it as it was, the rest of its line written.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { line, pierRules, ref, refsLead, refsShown } from "./testing/numbered-refs.ts";
import { run } from "./testing/toc.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const token = (shown: string): string => `⟦field REF: "${shown}"⟧`;
/** The first line that holds `part`, with each pair's first words as its second. */
const edited =
  (part: string, ...pairs: readonly (readonly [string, string])[]) =>
  (lines: string[]): string[] => {
    const at = lines.findIndex((l) => l.includes(part));
    expect(at, part).toBeGreaterThanOrEqual(0);
    const now = pairs.reduce((l, [a, b]) => l.replace(a, b), lines[at] ?? "");
    return lines.with(at, now);
  };
/** The clause "Dogs" and its text put in before "Swimming", as clause 2. */
function dogs(lines: string[]): string[] {
  const at = lines.findIndex((l) => l.endsWith("Swimming"));
  const like = (k: number): string => (lines[k] ?? "").replace(/^\{\w+\} /u, "").replace(/⟨[^⟩]*⟩ /u, "");
  const head = like(at).replace("Swimming", "Dogs");
  const text = like(at - 1).replace("A boat is tied at both ends.", "A dog is kept on a lead.");
  return lines.toSpliced(at, 0, head, text);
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

for (const track of [[], ["--track"]] as const) {
  const how = track.length === 0 ? "" : ", tracked";
  describe(`a number typed over a reference's${how}`, () => {
    it("is right where its clause has it after the save, and the line's other words are written", async () => {
      const file = pierRules();
      const { exit, text } = await save(
        file,
        track,
        edited("A boat pays", [token("3"), token("X")], [token("4"), token("5")], [token("X"), token("4")], ["pays as", "is paid for as"]),
        edited("No one swims", [token("4"), token("5")]),
        edited("Rods come in", [token("3.1(b)"), token("4.1(b)")]),
        edited("A fee is due", [token("3"), token("4")]),
        dogs,
      );
      expect(exit, text).toBe(0);
      expect(refsShown(file)).toEqual(["4", "5", "5", "4.1(b)", "4"]);
      expect(refsLead(file)).toEqual(["_Ref103", "_Ref104", "_Ref104", "_Ref131", "_Ref103"]);
      expect(bodyLines(file).join("\n")).toContain("A boat is paid for as clauses");
      expect(text).not.toContain("leads to");
    });

    it("leads it to the other clause it names, and says so", async () => {
      const file = pierRules();
      const { exit, text } = await save(file, track, edited("A fee is due", [token("3"), token("4")], ["is due", "falls due"]));
      expect(exit, text).toBe(0);
      expect(bodyLines(file).some((l) => l.endsWith(`A fee falls due as clause ${token("4")} asks.`))).toBe(true);
      expect(refsLead(file)).toEqual(["_Ref103", "_Ref104", "_Ref104", "_Ref131", "_Ref104"]);
      expect(text).toContain('its reference "3" leads to "4. Lights" now');
    });

    it("leads it to a clause no reference named before, by a new bookmark", async () => {
      const file = pierRules();
      const { exit, text } = await save(file, track, edited("No one swims", [token("4"), token("4.1")]));
      expect(exit, text).toBe(0);
      expect(text).toContain('its reference "4" leads to "4.1 The lamps are lit at dusk." now');
      const name = refsLead(file)[2] ?? "";
      const xml = mainXml(file);
      const [, id] = new RegExp(`<w:bookmarkStart w:id="(\\d+)" w:name="${name}"/>`, "u").exec(xml) ?? [];
      const held = xml.slice(xml.indexOf(`w:name="${name}"`), xml.indexOf(`<w:bookmarkEnd w:id="${id}"/>`));
      expect(held).toContain("The lamps are lit at dusk.");
      expect(refsShown(file)[2]).toBe("4.1");
    });

    it("reads a number of the list its own clause stands in, the item under the same clause first", async () => {
      const file = pierRules(line(run("Nets"), "PierHead"), line(run("A net may be used:"), "PierText"), line(run("by day; and"), "PierItem"));
      const { exit, text } = await save(file, track, edited("Rods come in", [token("3.1(b)"), token("(a)")]));
      expect(exit, text).toBe(0);
      expect(text).toContain('its reference "3.1(b)" leads to "(a) from the end; and" now');
      expect(refsShown(file)[3]).toBe("(a)");
    });

    it("leaves it as it was where no clause has the number, and writes the rest of the line", async () => {
      const file = pierRules();
      const { exit, text } = await save(file, track, edited("A fee is due", [token("3"), token("44")], ["is due", "falls due"]));
      expect(exit, text).toBe(1);
      expect(text).toContain(`${token("44")} was not written, as no clause or heading is numbered 44`);
      expect(bodyLines(file).some((l) => l.endsWith(`A fee falls due as clause ${token("3")} asks.`))).toBe(true);
      expect(refsLead(file).at(-1)).toBe("_Ref103");
    });

    it("corrects one that showed an old number, and says so", async () => {
      const file = pierRules(line(`${run("Lamps, clause ")}${ref("_Ref104 \\r", "9")}${run(".")}`));
      const { exit, text } = await save(file, track, edited("Lamps, clause", [token("9"), token("4")]));
      expect(exit, text).toBe(0);
      expect(text).toContain('its reference "9" reads "4" now');
      expect(refsShown(file).at(-1)).toBe("4");
    });

    it("leads the one a line keeps where it takes the other out", async () => {
      const file = pierRules();
      const { exit, text } = await save(
        file,
        track,
        edited("A boat pays", [`clauses ${token("3")} and ${token("4")} say`, `clause ${token("5")} says`]),
      );
      expect(exit, text).toBe(0);
      expect(refsShown(file)).toEqual(["5", "4", "3.1(b)", "3"]);
      expect(refsLead(file)).toEqual(["_Ref105", "_Ref104", "_Ref131", "_Ref103"]);
    });
  });
}

describe("a tracked save that leads a reference to another clause", () => {
  for (const [verb, shown, leads] of [
    ["accept", "4", "_Ref104"],
    ["reject", "3", "_Ref103"],
  ] as const)
    it(`${verb}s to the reference ${verb === "accept" ? "as typed" : "as it was"}`, async () => {
      const file = pierRules();
      const { exit, text } = await save(file, ["--track"], edited("A fee is due", [token("3"), token("4")]));
      expect(exit, text).toBe(0);
      const done = await save(file, [], (lines) =>
        lines.map((l) => l.replace(/^(\s*↳ your) pending (?!: all)/u, `$1 ${verb} `)),
      );
      expect(done.exit, done.text).toBe(0);
      expect(refsShown(file).at(-1)).toBe(shown);
      expect(refsLead(file).at(-1)).toBe(leads);
    });
});

describe("a number typed over a reference of a kind a save cannot lead elsewhere", () => {
  it("is refused by its word alone where a simple field holds the reference", async () => {
    const f = pierRules(
      line(`${run("Lamps, clause ")}<w:fldSimple w:instr=" REF _Ref104 \\r \\h ">${run("4")}</w:fldSimple>${run(", are lit.")}`),
    );
    expect((await runAo(["open", f], {})).exit).toBe(0);
    editBody(f, (lines) =>
      lines.map((l) => (l.includes("Lamps, clause") ? l.replace('"4"', '"5"').replace("are lit", "burn") : l)),
    );
    const { exit, text } = await runAo(["save", f], {});
    expect(exit, text).toBe(1);
    expect(text).toContain("a simple field (w:fldSimple) cannot be led to 5");
    expect(bodyLines(f).some((l) => l.endsWith('Lamps, clause ⟦field REF: "4"⟧, burn.'))).toBe(true);
  });
});
