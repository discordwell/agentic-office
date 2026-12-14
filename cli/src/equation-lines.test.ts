// A line that holds an equation saves as the agent wrote it. Words written in an equation's place delete it whole, as
// leaving any ⟦…⟧ out of a line does: alone in its paragraph or among words, the line kept, replaced or deleted,
// directly or tracked. Words written around one keep it as it was, in its place.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
const mr = (t: string): string =>
  `<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">${t}</m:t></m:r>`;
const frac = (num: string, den: string): string =>
  `<m:f><m:num>${mr(num)}</m:num><m:den>${mr(den)}</m:den></m:f>`;
/** An equation alone in its paragraph, as Word writes a display equation, and one among words. */
const DISPLAY = `<m:oMathPara><m:oMath>${mr("V = ")}${frac("40", "2")}${mr(" × 3 = 60")}</m:oMath></m:oMathPara>`;
const INLINE = `<m:oMath>${mr("Q = ")}${frac("V", "t")}</m:oMath>`;
const FLOW = "The flow is ⟦equation⟧ litres a minute, near enough.";
const cistern = (): string =>
  wordFile(
    "Cistern.docx",
    [
      para(run("The cistern holds 40 litres of rain.")),
      `<w:p><w:pPr><w:spacing w:before="60" w:after="120"/></w:pPr>${DISPLAY}</w:p>`,
      para(run("The pump lifts it in four minutes.")),
      para(run("The flow is "), INLINE, run(" litres a minute, near enough.")),
    ].join(""),
  );

/** A line's words, after its anchor. */
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} /u, "");
const isDisplay = (l: string): boolean => l.endsWith("⟦equation⟧") && !l.includes("flow");
const IN_WORDS = "V = 40 / 2 × 3 = 60 litres.";

/** The words of the paragraph that holds the equation's markup as it was, the equation as ⟦equation⟧; else null. */
function around(xml: string, equation: string): string | null {
  const at = xml.indexOf(equation);
  if (at < 0) return null;
  const paragraph = xml.slice(xml.lastIndexOf("<w:p>", at), xml.indexOf("</w:p>", at));
  return paragraph.replace(equation, "⟦equation⟧").replace(/<[^>]+>/gu, "");
}

async function saved(file: string, edit: (lines: string[]) => string[], track = false) {
  await runAo(["open", file], {});
  editBody(file, edit);
  return runAo(track ? ["save", file, "--track"] : ["save", file], {});
}

describe("a save of a line that holds an equation", () => {
  it("deletes an equation alone in its paragraph that words replace, and keeps the other as it was", async () => {
    const file = cistern();
    const said = await saved(file, (ls) =>
      ls.map((l) =>
        isDisplay(l)
          ? l.replace("⟦equation⟧", IN_WORDS)
          : l.replace("four minutes", "five minutes"),
      ),
    );
    expect(said.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).not.toContain("<m:oMathPara");
    expect(around(xml, INLINE)).toBe(FLOW);
    expect((await reopenedLines(file)).map(words)).toEqual(
      expect.arrayContaining([
        `[3 pt before · 6 pt after] ${IN_WORDS}`,
        "The pump lifts it in five minutes.",
        FLOW,
      ]),
    );
  });

  it("deletes an equation among words that words replace, and keeps the words around it", async () => {
    const file = cistern();
    const said = await saved(file, (ls) =>
      ls.map((l) => (l.includes("flow") ? l.replace("⟦equation⟧", "Q = V / t =") : l)),
    );
    expect(said.exit).toBe(0);
    const xml = mainXml(file);
    expect(around(xml, DISPLAY)).toBe("⟦equation⟧");
    expect(xml.split("<m:oMath>").length - 1).toBe(1);
    expect((await reopenedLines(file)).map(words)).toContain(
      "The flow is Q = V / t = litres a minute, near enough.",
    );
  });

  it.each([
    ["deleted", (ls: string[]) => ls.filter((l) => !isDisplay(l))],
    ["written as a new line", (ls: string[]) => ls.map((l) => (isDisplay(l) ? IN_WORDS : l))],
  ])("deletes the paragraph of an equation whose line is %s", async (_how, edit) => {
    const file = cistern();
    expect((await saved(file, edit)).exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).not.toContain("<m:oMathPara");
    expect(around(xml, INLINE)).toBe(FLOW);
    const lines = (await reopenedLines(file)).map(words);
    expect(lines.filter((l) => l.includes("⟦equation⟧"))).toEqual([FLOW]);
  });

  it("with --track, puts the equation in a deletion that Reject brings back and Accept takes", async () => {
    for (const choice of ["reject", "accept"] as const) {
      const file = cistern();
      const said = await saved(
        file,
        (ls) => ls.map((l) => (isDisplay(l) ? l.replace("⟦equation⟧", IN_WORDS) : l)),
        true,
      );
      expect(said.exit).toBe(0);
      expect(mainXml(file)).toMatch(/<w:del [^>]*><m:oMathPara>/u);
      expect(bodyLines(file).some((l) => /↳ .*pending deletion.*⟦equation⟧/u.test(l))).toBe(true);
      editBody(file, (ls) => ls.map((l) => (/^\s*↳ /u.test(l) ? l.replace("pending", choice) : l)));
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const xml = mainXml(file);
      expect([xml.includes("<w:del "), xml.includes("<w:ins ")]).toEqual([false, false]);
      expect(around(xml, DISPLAY)).toBe(choice === "reject" ? "⟦equation⟧" : null);
      expect(xml.includes(IN_WORDS)).toBe(choice === "accept");
    }
  });

  it("keeps each equation as it was, in its place, when the words around it change", async () => {
    const file = cistern();
    const said = await saved(file, (ls) =>
      ls.map((l) =>
        isDisplay(l)
          ? l.replace("⟦equation⟧", "Given: ⟦equation⟧ litres")
          : l.replace("near enough", "or close to it"),
      ),
    );
    expect(said.exit).toBe(0);
    const xml = mainXml(file);
    expect(around(xml, DISPLAY)).toBe("Given: ⟦equation⟧ litres");
    expect(around(xml, INLINE)).toBe(FLOW.replace("near enough", "or close to it"));
    expect((await reopenedLines(file)).map(words)).toEqual(
      expect.arrayContaining([
        "[3 pt before · 6 pt after] Given: ⟦equation⟧ litres",
        "The flow is ⟦equation⟧ litres a minute, or close to it.",
      ]),
    );
  });
});
