// Taking a mark off all a cell's or a line's words takes it off the spaces between them too: the ** or * around the
// words is gone, and a space with no marked word beside it cannot be bold or italic in the line. One change says it.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";
const WORDS = "Our best time is dusk at the toad pond.";
const OTHER = "Venez au crépuscule.";

/** A new Word file of `lines`, saved; then each mark sign in `signs` taken off, saved directly or tracked. */
async function unmarked(lines: readonly string[], signs: RegExp, track: boolean) {
  const file = written("Ponds.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, () => [...lines, END]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace(signs, "")));
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** The runs' own properties of the paragraphs holding `words`, a tracked change's record of them left out. */
const runProps = (file: string, words: string): string[] =>
  [...mainXml(file).matchAll(/<w:p\b[^>]*>(?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)]
    .map((m) => m[0])
    .filter((p) => p.replace(/<[^>]+>/gu, "").includes(words.slice(0, 8)))
    .flatMap((p) => [...p.matchAll(/<w:r>[\s\S]*?<\/w:r>/gu)].map((r) => r[0]))
    .map((r) => /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(r.replace(/<w:rPrChange\b[\s\S]*?<\/w:rPrChange>/gu, ""))?.[1] ?? "");

const on = (mark: "b" | "i") => new RegExp(`<w:${mark}/>|<w:${mark} w:val="(?:1|true|on)"/>`, "u");

describe("a mark taken off all of a cell's or a line's words", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`leaves no run of a cell bold, said once a cell${how}`, async () => {
      const { file, out } = await unmarked(
        ["Ponds.", `| **${WORDS}** | **${OTHER}** |`, "| Dusk | Toad pond |"],
        /\*\*/gu,
        track,
      );
      expect(out.text).not.toMatch(/Not saved|Not written/u);
      expect(out.exit).toBe(0);
      for (const words of [WORDS, OTHER])
        for (const props of runProps(file, words)) expect(props).not.toMatch(on("b"));
      expect(out.text.match(/made not bold/gu)).toHaveLength(2);
      expect(bodyLines(file).join("\n")).not.toContain("<b>");
    });

    it(`leaves no run of a line italic${how}`, async () => {
      const { file, out } = await unmarked([`*${WORDS}*`], /\*/gu, track);
      expect(out.exit).toBe(0);
      for (const props of runProps(file, WORDS)) expect(props).not.toMatch(on("i"));
      expect(out.text.match(/made not italic/gu)).toHaveLength(1);
    });
  }

  it("takes bold off the words after the one left bold, in one change", async () => {
    const file = written("Ponds.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    editBody(file, () => [`**${WORDS}**`, END]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const rest = WORDS.slice("Our ".length);
    editBody(file, (ls) => ls.map((l) => l.replace(`**${WORDS}**`, `**Our** ${rest}`)));
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(0);
    expect(out.text.match(/made not bold/gu)).toHaveLength(1);
    expect(out.text).toContain(`"${rest}" made not bold`);
    expect(bodyLines(file).find((l) => l.includes("Our"))).toMatch(
      new RegExp(`^\\{\\w{6}\\} \\*\\*Our\\*\\* ${rest.replace(".", "\\.")}$`, "u"),
    );
  });
});
