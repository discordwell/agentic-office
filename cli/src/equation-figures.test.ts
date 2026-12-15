// An equation's line shows what the equation says in Word's linear form, and a save writes a changed figure, symbol
// or word into the equation in place: its fractions, scripts and run looks kept, directly or tracked. A new structure
// (a sign deleted, a new fraction or script) writes the equation anew in its place; a form a line cannot write is
// refused with what to write instead, and leaves the equation as it was. An equation the line shows unchanged is byte
// for byte as it was.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const LOOK =
  '<m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
const mr = (t: string): string => `<m:r>${LOOK}<m:t xml:space="preserve">${t}</m:t></m:r>`;
const sub = (base: string, low: string): string =>
  `<m:sSub><m:e>${mr(base)}</m:e><m:sub>${mr(low)}</m:sub></m:sSub>`;
const sup = (base: string, high: string): string =>
  `<m:sSup><m:e>${mr(base)}</m:e><m:sup>${mr(high)}</m:sup></m:sSup>`;
const frac = (num: string, den: string): string =>
  `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
const display = (equation: string): string =>
  `<w:p><w:pPr><w:spacing w:before="60" w:after="120"/></w:pPr>${equation}</w:p>`;

/** The flow into the barrel: a subscript, a fraction of symbols and one of figures (one of which holds a slash). */
const FLOW = `<m:oMathPara><m:oMath>${sub("Q", "in")}${mr(" = ")}${frac(mr("A × r"), mr("1000"))}${mr(" = ")}${frac(mr("12 × 25"), mr("1000 (mm/m)"))}${mr(" = 0.30 m³")}</m:oMath></m:oMathPara>`;
const FLOW_FORM = "Q_in = (A × r)/(1000) = (12 × 25)/(1000 (mm/m)) = 0.30 m³";
/** The barrel's volume, which no edit touches. */
const VOLUME = `<m:oMathPara><m:oMath>${mr("V = ")}${frac(`${mr("π × ")}${sup("d", "2")}`, mr("4"))}${mr(" × h")}</m:oMath></m:oMathPara>`;
const VOLUME_FORM = "V = (π × d^2)/(4) × h";
/** An equation among words. */
const PIPE = `<m:oMath>${sub("L", "p")}${mr(" = 4.5 m")}</m:oMath>`;
const PIPE_LINE = "The downpipe runs ⟦equation L_p = 4.5 m⟧ to the drain.";

const barrel = (): string =>
  wordFile(
    "Rain barrel.docx",
    [
      `<w:p>${run("The barrel takes the shed roof's rain.")}</w:p>`,
      display(FLOW),
      `<w:p>${run("The downpipe runs ")}${PIPE}${run(" to the drain.")}</w:p>`,
      display(VOLUME),
    ].join(""),
  );

/** A line's words, after its anchor and its look words. */
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} (\[[^\]]*\] )?/u, "");
const token = (form: string): string => `⟦equation ${form}⟧`;

async function saved(file: string, from: string, to: string, track = false) {
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => (l.includes(from) ? l.replace(from, to) : l)));
  return runAo(track ? ["save", file, "--track"] : ["save", file], {});
}

const count = (xml: string, tag: string): number => xml.split(`<${tag}>`).length - 1;

describe("an equation's line", () => {
  it("shows what each equation says, its structure as Word's linear form writes it", async () => {
    const file = barrel();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(bodyLines(file).map(words)).toEqual(
      expect.arrayContaining([token(FLOW_FORM), PIPE_LINE, token(VOLUME_FORM)]),
    );
  });

  it("writes a changed figure into the equation in place, its fraction, script and run looks kept", async () => {
    const file = barrel();
    const was = mainXml(file);
    const said = await saved(
      file,
      "(12 × 25)/(1000 (mm/m)) = 0.30",
      "(12 × 40)/(1000 (mm/m)) = 0.48",
    );
    expect(said.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).toContain('<m:t xml:space="preserve">12 × 40</m:t>');
    expect(xml).toContain('<m:t xml:space="preserve"> = 0.48 m³</m:t>');
    for (const tag of ["m:f", "m:sSub", "m:num", "m:den", 'm:sty m:val="p"/'])
      expect([tag, count(xml, tag)]).toEqual([tag, count(was, tag)]);
    expect(xml.split(LOOK).length).toBe(was.split(LOOK).length);
    expect(xml).toContain(PIPE);
    expect(xml).toContain(VOLUME);
    expect((await reopenedLines(file)).map(words)).toContain(
      token(FLOW_FORM.replace("12 × 25", "12 × 40").replace("0.30", "0.48")),
    );
  });

  it("writes a changed symbol, and a figure of an equation among words with the words around it", async () => {
    const file = barrel();
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l) =>
        l
          .replace(" = 0.30 m³", " ≈ 0.30 m³")
          .replace("L_p = 4.5 m⟧ to the drain", "L_p = 6.0 m⟧ to the soakaway"),
      ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).toContain('<m:t xml:space="preserve"> ≈ 0.30 m³</m:t>');
    expect(xml).toContain(PIPE.replace(" = 4.5 m", " = 6.0 m"));
    expect((await reopenedLines(file)).map(words)).toEqual(
      expect.arrayContaining([
        token(FLOW_FORM.replace(" = 0.30", " ≈ 0.30")),
        "The downpipe runs ⟦equation L_p = 6.0 m⟧ to the soakaway.",
      ]),
    );
  });

  it("writes a word typed in place of a script's whole word into the script", async () => {
    const file = barrel();
    const said = await saved(file, "Q_in =", "Q_out =");
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).toContain(`<m:oMathPara><m:oMath>${sub("Q", "out")}${mr(" = ")}`);
    expect((await reopenedLines(file)).map(words)).toContain(
      token(FLOW_FORM.replace("Q_in", "Q_out")),
    );
  });

  it.each([
    ["a sign deleted", "(12 × 25)/(1000 (mm/m))", "12 × 25/1000 (mm/m)"],
    ["a new fraction typed", "= 0.30 m³", "= 0.30 m³ + (1)/(2)"],
    ["a new script typed", "(A × r)", "(A_r × r)"],
  ])(
    "writes the equation anew in its place when %s, as its line shows it",
    async (_how, from, to) => {
      const file = barrel();
      const said = await saved(file, from, to);
      expect(said.exit, said.text).toBe(0);
      const xml = mainXml(file);
      expect(xml).not.toContain(FLOW);
      expect(xml).toContain(VOLUME);
      expect((await reopenedLines(file)).map(words)).toContain(token(FLOW_FORM.replace(from, to)));
    },
  );

  it("refuses a part of a fraction emptied, names what a line writes, and leaves the equation as it was", async () => {
    const file = barrel();
    const was = mainXml(file);
    const said = await saved(file, "(A × r)/(1000)", "()/(1000)");
    expect(said.text).toContain("was not written: a fraction's part is empty");
    expect(said.text).toContain("write the working as words");
    expect(mainXml(file)).toBe(was);
    expect((await reopenedLines(file)).map(words)).toContain(token(FLOW_FORM));
  });

  it("is named in the receipt when the save replaced a figure in the text that the equation still shows", async () => {
    const STALE =
      "Equations this save left as they were still show a figure it replaced in the text";
    const roof = (): string =>
      wordFile(
        "Roof.docx",
        [`<w:p>${run("The roof gives 12 m² of catchment.")}</w:p>`, display(FLOW)].join(""),
      );
    const left = roof();
    await runAo(["open", left], {});
    editBody(left, (ls) => ls.map((l) => l.replace("12 m²", "15 m²")));
    const leftSaid = await runAo(["save", left], {});
    const both = roof();
    await runAo(["open", both], {});
    editBody(both, (ls) =>
      ls.map((l) => l.replace("12 m²", "15 m²").replace("(12 × 25)", "(15 × 25)")),
    );
    const bothSaid = await runAo(["save", both], {});
    const line = bodyLines(left).findIndex((l) => l.includes("⟦equation Q_in")) + 1;
    expect({
      left: leftSaid.text.split("\n").filter((l) => l.startsWith(STALE)),
      both: bothSaid.text.split("\n").filter((l) => l.startsWith(STALE)),
    }).toEqual({
      left: [expect.stringContaining(`body.md line ${line} shows 12.`) as unknown],
      both: [],
    });
  });

  it("with --track, marks the changed figure inside the equation, which Reject takes back and Accept keeps", async () => {
    // Adjacent runs of the equation's look joined: the tracked edit cuts the run at its changed figure.
    const joined = (xml: string): string =>
      xml.replaceAll(`</m:t></m:r><m:r>${LOOK}<m:t xml:space="preserve">`, "");
    for (const choice of ["reject", "accept"] as const) {
      const file = barrel();
      const said = await saved(file, "= 0.30 m³", "= 0.48 m³", true);
      expect(said.exit).toBe(0);
      const xml = mainXml(file);
      expect(xml).toContain(
        `<m:oMathPara><m:oMath>${sub("Q", "in")}${mr(" = ")}${frac(mr("A × r"), mr("1000"))}`,
      );
      expect(xml).toMatch(
        /<w:del [^>]*><m:r>(?:(?!<\/m:r>).)*0\.30<\/m:t><\/m:r><\/w:del><w:ins [^>]*><m:r>(?:(?!<\/m:r>).)*0\.48<\/m:t><\/m:r><\/w:ins>/u,
      );
      const lines = bodyLines(file);
      expect(lines.map(words)).toContain(token(FLOW_FORM.replace("0.30", "0.48")));
      expect(lines.some((l) => /↳ .*pending deletion.*: "0\.30"$/u.test(l))).toBe(true);
      editBody(file, (ls) => ls.map((l) => (/^\s*↳ /u.test(l) ? l.replace("pending", choice) : l)));
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const now = joined(mainXml(file));
      expect([now.includes("<w:del "), now.includes("<w:ins ")]).toEqual([false, false]);
      expect(now.includes(FLOW)).toBe(choice === "reject");
      expect(now.includes(FLOW.replace(" = 0.30 m³", " = 0.48 m³"))).toBe(choice === "accept");
    }
  });
});
