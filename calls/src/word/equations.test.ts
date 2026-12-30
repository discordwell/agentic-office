// An equation shows on its line in Word's linear form and takes changes there: a figure in its place inside the
// equation, a new structure as an equation made anew, and every form a line shows is written back as it reads.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { cell, file, grid, p, saved, under, written } from "../testing/word-folder.ts";
import { reviewed, turned, whole, words } from "../testing/word-marks.ts";
import { para, partOf, run } from "../testing/word.ts";

const LOOK = '<m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
const mr = (t: string): string => `<m:r>${LOOK}<m:t xml:space="preserve">${t}</m:t></m:r>`;
const math = (inner: string): string => `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${inner}</m:oMath>`;
const display = (inner: string): string => para(`<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>${inner}</m:oMath></m:oMathPara>`, { props: '<w:pStyle w:val="Normal"/>' });
const sub = (base: string, low: string): string => `<m:sSub><m:e>${mr(base)}</m:e><m:sub>${mr(low)}</m:sub></m:sSub>`;
const frac = (num: string, den: string): string => `<m:f><m:num>${mr(num)}</m:num><m:den>${mr(den)}</m:den></m:f>`;
const FLOW = `${sub("Q", "in")}${mr(" = ")}${frac("12 × 25", "1000")}${mr(" = 0.30 m³")}`;
const FORM = "Q_in = (12 × 25)/(1000) = 0.30 m³";
const PIPE = math(`${sub("L", "p")}${mr(" = 4.5 m")}`);
const eq = (form: string): string => `⟦equation ${form}⟧`;
/** A flow shown by itself, a length among words and one in a cell. */
const barrel = (): Uint8Array => file(p("The barrel takes the rain."), display(FLOW), para(run("The pipe runs ") + PIPE + run(" to the drain.")), grid("", cell("x").replace(run("x"), math(mr("V = 2")))), p("End."));

describe("an equation's line", () => {
  it("shows what it says", async () => {
    expect(await words(barrel())).toEqual(["The barrel takes the rain.", eq(FORM), `The pipe runs ${eq("L_p = 4.5 m")} to the drain.`, `| ${eq("V = 2")} |`, "End."]);
  });
  it("writes a changed figure, sign or script's word in its place, and leaves the rest of the equation as it was", async () => {
    const s = await saved(barrel(), written(["12 × 25", "12 × 40"], ["= 0.30", "≈ 0.48"], ["Q_in", "Q_out"], ["L_p = 4.5 m⟧ to the drain", "L_p = 6 m⟧ to the well"], ["V = 2", "V = 3"]));
    const now = partOf(barrel()).replace("12 × 25", "12 × 40").replace(" = 0.30", " ≈ 0.48").replace(">in<", ">out<").replace("4.5 m", "6 m").replace("the drain", "the well").replace("V = 2", "V = 3");
    expect(whole(partOf(s.file))).toBe(whole(now));
  });
  it("tracked, marks the changed figure alone inside the equation, which both answers take", async () => {
    const r = await reviewed(barrel(), written(["12 × 25", "12 × 40"], ["4.5 m", "6 m"], ["V = 2", "V = 3"]));
    expect(partOf(r.pending.file).match(/<w:(?:del|ins) /gu)).toHaveLength(6);
    expect(await words(r.accepted.file)).toEqual((await words(barrel())).map((l) => l.replace("12 × 25", "12 × 40").replace("4.5 m", "6 m").replace("V = 2", "V = 3")));
    expect(await words(r.rejected.file)).toEqual(await words(barrel()));
    expect(partOf(r.rejected.file).match(/<m:f>|<m:sSub>/gu)).toHaveLength(3);
  });
  it("written with another structure is made anew in its paragraph and look", () =>
    each([
      ["a fraction taken apart", "(12 × 25)/(1000)", "12 × 25/1000"],
      ["a new fraction", "= 0.30 m³", "= 0.30 m³ + (1)/(2)"],
      ["a new script", "(12 × 25)", "(A_r × 25)"],
    ], async (_, was, now) => {
      const s = await saved(barrel(), written([was, now]));
      expect((await words(s.file))[1]).toBe(eq(FORM.replace(was, now)));
      expect(partOf(s.file)).toMatch(/<w:pStyle w:val="Normal"\/><\/w:pPr><m:oMathPara[^>]*><m:oMathParaPr><m:jc m:val="left"\/>/u);
      expect(partOf(s.file)).toContain(LOOK);
    }));
  it("stays as it is while the words round it change, and goes where words replace it; tracked, a rejection brings it back", async () => {
    const s = await saved(barrel(), written(["The pipe runs", "The hose runs"]));
    expect(partOf(s.file)).toContain(PIPE);
    const r = await reviewed(barrel(), (l) => l.filter((x) => !x.includes("Q_in")).map((x) => x.replace(eq("L_p = 4.5 m"), "far")));
    expect([partOf(r.accepted.file).match(/<m:oMath\b/gu)?.length, await words(r.rejected.file)]).toEqual([1, await words(barrel())]);
  });
  it("with a part left empty is refused, naming the form, and the file stays as it was", async () => {
    const s = await saved(barrel(), written([FORM, "Q_in = ()/(1000)"]));
    expect([s.told.includes(`${eq("Q_in = ()/(1000)")} was not written`), s.told.includes("(a)/(b)"), s.outcome]).toEqual([true, true, "refused"]);
  });
});

describe("a new equation", () => {
  it("of each kind is written as Word's own structure and reads back as typed", () =>
    each([
      ["x_(n-1) = (a+b)/(2)", "m:sSub"], ["E = m·c^2", "m:sSup"], ["x_i^2 = 4", "m:sSubSup"], ["d = √(a^2+b^2)", "m:rad"], ["r = √(3&V)", "m:deg"], ["y = [a+b]", "m:d"],
      ["S = ∑_(i=1)^(n)▒(x_i)", "m:nary"], ["u = sin (ωt) + cos φ", "m:func"], ["A = ■(1&0@0&1)", "m:m"], ["(x)̂ = 1", "m:acc"], ["¯(z) = 2", "m:bar"], ["lim┬(n→∞) a_n = 0", "m:limLow"],
      ["_(1)^(2)(F) = 3", "m:sPre"], ["█(x+y=1@x-y=0)", "m:eqArr"], ["(a)¦(b) = 1", "m:f"], ["⏞(a+b) = c", "m:groupChr"], ["□(E) = 1", "m:borderBox"],
    ], async (form, tag) => {
      const s = await saved(file(p("Rules.")), under("Rules.", eq(form)));
      expect([await words(s.file), partOf(s.file).includes(`<${tag}>`)]).toEqual([["Rules.", eq(form)], true]);
    }));
  it("among words or as a copy of another takes the look of those beside it, and goes with its line", async () => {
    const r = await reviewed(barrel(), under("to the drain", `The hose runs ${eq("(h)/(2)")}.`, eq(FORM.replace("25", "40"))));
    expect(partOf(r.accepted.file)).toContain(display(FLOW).replace("12 × 25", "12 × 40").replace(/^.*?<m:oMath>|<\/m:oMath>.*$/gu, ""));
    const hose = partOf(r.accepted.file).match(/<w:p>.*?<\/w:p>/gsu)?.find((x) => x.includes("The hose")) ?? "";
    expect([hose.includes(LOOK), await words(r.rejected.file)]).toEqual([true, await words(barrel())]);
  });
});

describe("an equation with another person's pending change", () => {
  const by = 'w:author="Tove Berg" w:date="2027-03-01T09:00:00Z"';
  const theirs = (): Uint8Array => file(display(`${mr("t = ")}<w:del w:id="31" ${by}>${mr("240 min")}</w:del><w:ins w:id="32" ${by}>${mr("200 min")}</w:ins>${mr(" × 2")}`));
  it("reads as it would stand once accepted, and each change is decided for itself", async () => {
    expect((await words(theirs()))[0]).toBe(eq("t = 200 min × 2"));
    const after = async (choice: "accept" | "reject") => (await words((await saved(theirs(), turned(choice))).file))[0];
    expect([await after("accept"), await after("reject")]).toEqual([eq("t = 200 min × 2"), eq("t = 240 min × 2")]);
  });
  it("keeps it through a tracked change of another part, and is not changed directly", async () => {
    const s = await saved(theirs(), written([" × 2", " × 3"]), { tracked: true });
    expect([31, 32].map((id) => s.xml().includes(`w:id="${id}" ${by}>`))).toEqual([true, true]);
    const t = await saved(theirs(), written(["200 min", "210 min"]));
    expect([t.outcome, /pending/u.test(t.told)]).toEqual(["refused", true]);
    const u = await saved(theirs(), written(["200 min", "210 min"]), { tracked: true });
    expect((await words(u.file))[0]).toBe(eq("t = 210 min × 2"));
  });
});
