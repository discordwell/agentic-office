// A line adds a new equation written in the linear form a line shows one in: alone on its line a display equation,
// among words an inline one, alone in a table cell as that table's own are. A copy of an equation of the file with
// new figures comes out as its source, element for element; any other form takes the look of the nearest equation of
// its kind, or Word's own in a file with none; each reads back as typed. Tracked, each is an insertion that Reject
// takes out and Accept keeps as the direct save writes it. An equation given a new structure is written anew in its
// place, and a form a line cannot write is refused as an equation, with the forms it can.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, reopenedLines } from "./testing/files.ts";
import { heldCount } from "./testing/held-count.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const LOOK =
  '<m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="22"/></w:rPr>';
const mr = (t: string): string => `<m:r>${LOOK}<m:t xml:space="preserve">${t}</m:t></m:r>`;
const sub = (base: string, low: string): string =>
  `<m:sSub><m:e>${mr(base)}</m:e><m:sub>${mr(low)}</m:sub></m:sSub>`;
const sup = (base: string, high: string): string =>
  `<m:sSup><m:e>${mr(base)}</m:e><m:sup>${mr(high)}</m:sup></m:sSup>`;
const frac = (num: string, den: string): string =>
  `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
const SPACED = '<w:pPr><w:spacing w:before="60" w:after="120"/></w:pPr>';
/** The heater's power, alone in its paragraph and set left. */
const POWER = `<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>${sub("P", "h")}${mr(" = ")}${frac(sup("U", "2"), mr("R"))}${mr(" = ")}${frac(sup("230", "2"), mr("48"))}${mr(" ≈ 1102 W")}</m:oMath></m:oMathPara>`;
const POWER_FORM = "P_h = (U^2)/(R) = (230^2)/(48) ≈ 1102 W";
/** Its current, among words. */
const CURRENT = `<m:oMath>${sub("I", "h")}${mr(" = 4.8 A")}</m:oMath>`;
/** The cable's drop, alone in a table cell. */
const DROP = `<m:oMath>${mr("ΔU = 0.7 V")}</m:oMath>`;
const cell = (inner: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${inner}</w:p></w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(run("Loss"))}${cell(DROP)}</w:tr></w:tbl>`;

const heater = (): string =>
  wordFile(
    "Glasshouse heater.docx",
    [
      `<w:p>${run("The heater warms the glasshouse at night.")}</w:p>`,
      `<w:p>${SPACED}${POWER}</w:p>`,
      `<w:p>${run("The cable carries ")}${CURRENT}${run(" at full load.")}</w:p>`,
      TABLE,
      `<w:p>${run("Checked before winter.")}</w:p>`,
    ].join(""),
  );

const token = (form: string): string => `⟦equation ${form}⟧`;
/** A line's words, after its anchor and its look words. */
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} (\[[^\]]*\] )?/u, "");
const count = (xml: string, tag: string): number =>
  xml.split(new RegExp(`<${tag}[ >]`, "u")).length - 1;
/** Each equation of the main part, in order. */
const equationsOf = (xml: string): string[] =>
  xml.match(/<m:oMathPara>.*?<\/m:oMathPara>|<m:oMath>.*?<\/m:oMath>/gsu) ?? [];
const holding = (xml: string, text: string): string =>
  equationsOf(xml).find((e) => e.includes(`>${text}</m:t>`)) ?? "";

/** The power's copy with two figures changed, a new equation among words, and one alone in the table's cell. */
const COPY_FORM = "P_h = (U^2)/(R) = (230^2)/(53) ≈ 998 W";
const COPY = POWER.replace(mr("48"), mr("53")).replace(mr(" ≈ 1102 W"), mr(" ≈ 998 W"));
const SENTENCE = `Checked before winter, at ${token("T_min = 5 °C")} and below.`;
const CELL = token("ΔU_lim = 1.2 V");
const ROW = `| Limit | ${token("ΔU_max = 1.5 V")} |`;
const added = (ls: string[]): string[] =>
  inserted(
    POWER_FORM,
    token(COPY_FORM),
  )(ls).map((l) => l.replace("Checked before winter.", SENTENCE).replace("Loss", CELL));

async function saved(file: string, edit: (lines: string[]) => string[], track = false) {
  await runAo(["open", file], {});
  editBody(file, edit);
  return runAo(track ? ["save", file, "--track"] : ["save", file], {});
}

const turned = (lines: string[], choice: string): string[] =>
  lines.map((l) => (/^\s*↳ /u.test(l) ? l.replace("pending", choice) : l));

describe("a new equation in a line", () => {
  it("copies an equation given new figures element for element, and makes one among words and one in a cell in their neighbours' looks", async () => {
    const file = heater();
    const said = await saved(file, (ls) => inserted("ΔU = 0.7 V", ROW)(added(ls)));
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).toContain(`<w:p>${SPACED}${POWER}</w:p>`);
    expect(xml).toContain(`<w:p>${SPACED}${COPY}</w:p>`);
    const inline = holding(xml, "min");
    expect(inline.startsWith("<m:oMath><m:sSub>")).toBe(true);
    const cells = [holding(xml, "lim"), holding(xml, "max")];
    for (const made of [inline, ...cells]) {
      expect(made.startsWith("<m:oMath><m:sSub>")).toBe(true);
      expect(made.split("<m:r>").length).toBe(made.split(`<m:r>${LOOK}`).length);
    }
    const lines = (await reopenedLines(file)).map(words);
    expect(lines).toEqual(expect.arrayContaining([token(POWER_FORM), token(COPY_FORM), SENTENCE]));
    expect(lines.some((l) => l.includes(CELL) && l.includes(token("ΔU = 0.7 V")))).toBe(true);
    expect(lines.some((l) => l.endsWith(ROW))).toBe(true);
  });

  it("writes each structure a line shows, and reads each back as typed", async () => {
    const forms: readonly (readonly [string, string])[] = [
      ["x_(n-1) = (a+b)/(2)", "m:sSub"],
      ["E = m·c^2", "m:sSup"],
      ["x_i^2 = 4", "m:sSubSup"],
      ["d = √(a^2+b^2)", "m:rad"],
      ["r = √(3&V)", "m:deg"],
      ["y = [a+b]", "m:d"],
      ["S = ∑_(i=1)^(n)▒(x_i)", "m:nary"],
      ["u = sin (ωt) + cos φ", "m:func"],
      ["A = ■(1&0@0&1)", "m:m"],
      ["(x)̂ = 1", "m:acc"],
      ["¯(z) = 2", "m:bar"],
      ["lim┬(n→∞) a_n = 0", "m:limLow"],
      ["_(1)^(2)(F) = 3", "m:sPre"],
      ["█(x+y=1@x-y=0)", "m:eqArr"],
      ["(a)¦(b) = 1", "m:f"],
      ["⏞(a+b) = c", "m:groupChr"],
      ["□(E) = 1", "m:borderBox"],
    ];
    const file = heater();
    const was = mainXml(file);
    const said = await saved(
      file,
      inserted("Checked before winter.", ...forms.map(([f]) => token(f))),
    );
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    const lines = (await reopenedLines(file)).map(words);
    for (const [form, tag] of forms) {
      expect([form, lines.includes(token(form))]).toEqual([form, true]);
      expect([tag, count(xml, tag) > count(was, tag)]).toEqual([tag, true]);
    }
    expect(holding(xml, "n-1")).toContain(`<m:sub><m:r>${LOOK}<m:t>n-1</m:t></m:r></m:sub>`);
  });

  it("with --track, inserts each new equation, counted once, which Reject takes out and Accept keeps as the direct save writes it", async () => {
    const direct = heater();
    expect((await saved(direct, added)).exit).toBe(0);
    const directEquations = equationsOf(mainXml(direct));
    const one = heater();
    const counted = await saved(one, inserted(POWER_FORM, token(COPY_FORM)), true);
    expect(heldCount(counted.text)).toBe(
      "1 tracked change (1 insertion)",
    );
    expect(mainXml(one)).toMatch(
      /<w:ins [^>]*><m:oMathPara><m:oMathParaPr>.*?<\/m:oMathPara><\/w:ins>/su,
    );
    const made = heater();
    const madeLines = (await reopenedLines(made)).map(words);
    for (const choice of ["reject", "accept"] as const) {
      const file = heater();
      expect((await saved(file, added, true)).exit).toBe(0);
      const xml = mainXml(file);
      expect(xml).toContain(COPY);
      expect(xml).toMatch(
        new RegExp(`<w:ins [^>]*>${COPY.replace(/[.*+?^${}()|[\]\\/]/gu, "\\$&")}</w:ins>`, "u"),
      );
      expect(bodyLines(file).map(words)).toEqual(
        expect.arrayContaining([token(COPY_FORM), SENTENCE]),
      );
      editBody(file, (ls) => turned(ls, choice));
      const decided = await runAo(["save", file], {});
      expect(decided.exit, decided.text).toBe(0);
      const now = mainXml(file);
      expect(now).not.toMatch(/<w:(?:ins|del) /u);
      if (choice === "reject") expect((await reopenedLines(file)).map(words)).toEqual(madeLines);
      else expect(equationsOf(now)).toEqual(directEquations);
    }
  });

  it("takes Word's own look in a file with no equation, whose guide teaches no form", async () => {
    const file = wordFile(
      "Pond liner.docx",
      [
        `<w:p>${run("The liner covers the pond.")}</w:p>`,
        `<w:p>${run("It weighs little.")}</w:p>`,
      ].join(""),
    );
    await runAo(["open", file], {});
    expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8")).not.toContain("⟦equation");
    editBody(file, (ls) =>
      inserted(
        "The liner covers",
        token("A = π·r^2"),
      )(ls).map((l) => l.replace("It weighs little.", `It weighs ${token("m = ρ·A·t")} in all.`)),
    );
    const said = await runAo(["save", file], {});
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    const word = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
    expect(holding(xml, "A = π·")).toMatch(/^<m:oMathPara><m:oMath>/u);
    expect(holding(xml, "A = π·")).toContain(`<m:r>${word}<m:t>A = π·</m:t></m:r>`);
    expect(holding(xml, "m = ρ·A·t")).toBe(
      `<m:oMath><m:r>${word}<m:t>m = ρ·A·t</m:t></m:r></m:oMath>`,
    );
    expect((await reopenedLines(file)).map(words)).toEqual(
      expect.arrayContaining([token("A = π·r^2"), `It weighs ${token("m = ρ·A·t")} in all.`]),
    );
  });

  it("is taught by the guide of a file whose lines show an equation", async () => {
    const file = heater();
    await runAo(["open", file], {});
    expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8")).toContain(
      "or write a new one in that form",
    );
  });

  it("writes an equation given a new structure anew in its place, in its own look and paragraph", async () => {
    const restructured = `${POWER_FORM} = (1.1)/(1) kW`;
    const file = heater();
    const said = await saved(file, (ls) =>
      ls.map((l) => l.replace(token(POWER_FORM), token(restructured))),
    );
    expect(said.exit, said.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).not.toContain(POWER);
    const remade = holding(xml, " kW");
    expect(
      remade.startsWith(
        '<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>',
      ),
    ).toBe(true);
    expect(xml).toContain(`<w:p>${SPACED}${remade}</w:p>`);
    expect((await reopenedLines(file)).map(words)).toContain(token(restructured));
  });

  it.each([
    [
      "on a line of its own",
      (ls: string[]) => inserted("Checked before winter.", token("x = ()/(2)"))(ls),
    ],
    [
      "among words",
      (ls: string[]) =>
        ls.map((l) => l.replace("Checked before winter.", `Checked at ${token("x = ()/(2)")}.`)),
    ],
  ])(
    "refuses a form a line cannot write %s, naming an equation and the forms a line writes",
    async (_where, edit) => {
      const file = heater();
      const was = mainXml(file);
      const said = await saved(file, edit);
      expect(said.text).toContain(
        `${token("x = ()/(2)")} was not written: a fraction's part is empty. A line writes an equation in Word's linear form, as (a)/(b)`,
      );
      expect(said.text).not.toContain("A symbol");
      expect(mainXml(file)).toBe(was);
    },
  );

  it("shows a script's part of more than a name or a number in brackets, and a bracket a function takes once", async () => {
    const fn = `<m:func><m:fName>${mr("sin")}</m:fName><m:e><m:d><m:e>${mr("x+y")}</m:e></m:d></m:e></m:func>`;
    const file = wordFile(
      "Bench rig.docx",
      `<w:p>${run("The rig steps by ")}<m:oMath>${sub("x", "n-1")}${mr(" + ")}${fn}</m:oMath>${run(" each time.")}</w:p>`,
    );
    await runAo(["open", file], {});
    expect(bodyLines(file).map(words)).toContain(
      `The rig steps by ${token("x_(n-1) + sin (x+y)")} each time.`,
    );
  });
});
