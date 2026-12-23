// ao check on a Word file whose equations a program wrote anew as one text: the fractions and the raised and lowered
// parts are gone, and the check names them; an equation with new figures in its own build, a new one and one that was
// flat before are none.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const mr = (t: string): string => `<m:r><m:t xml:space="preserve">${t}</m:t></m:r>`;
const sub = (base: string, low: string): string => `<m:sSub><m:e>${mr(base)}</m:e><m:sub>${mr(low)}</m:sub></m:sSub>`;
const frac = (num: string, den: string): string => `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
const equation = (inner: string): string => `<w:p><m:oMathPara><m:oMath>${inner}</m:oMath></m:oMathPara></w:p>`;
const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
/** The flow into a rain barrel for a roof of so many square metres. */
const flow = (roof: string, sum: string): string => equation(`${sub("Q", "in")}${mr(" = ")}${frac(mr(`${roof} × 25`), mr("1000"))}${mr(` = ${sum} m³`)}`);
const note = (...body: readonly string[]): string => wordFile("Rain barrel.docx", [para("The barrel takes the shed roof's rain."), ...body].join(""));

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const FIX = "Take each as it was in the old file and change only the figures in its m:t texts, so that its m:f and m:sSub parts stay.";

it("names an equation written anew as one text", async () => {
  const flat = "Qin = 14 × 25 / 1000 = 0.35 m³";
  const line = `- the equation "${flat}": it was set with a fraction and a raised or lowered part, and has none now. ${FIX}`;
  expect(await findings(note(equation(mr(flat))), note(flow("12", "0.30")))).toEqual([line]);
  // Typed as plain words, the equation itself is gone, said as a person reads it: a fraction is no longer number.
  expect(await findings(note(para(flat)), note(flow("12", "0.30")))).toEqual(['- the text: the equation "Q_in = (12 × 25)/(1000) = 0.30 m³" after "The barrel takes the shed roof\'s rain." is gone.']);
  // The one beside it keeps its build.
  expect(await findings(note(flow("12", "0.30"), equation(mr(flat))), note(flow("12", "0.30"), flow("13", "0.33")))).toEqual([line]);
});

it("says nothing of new figures in the equation's own build, a new flat equation, one flat before, or one taken out", async () => {
  const old = note(flow("12", "0.30"));
  expect(await findings(note(flow("14", "0.35")), old)).toEqual([]);
  expect(await findings(note(flow("12", "0.30"), equation(mr("V = 0.30 m³"))), old)).toEqual([]);
  expect(await findings(note(flow("12", "0.30"), para("Qin = 0.30 m³ is what the barrel holds.")), old)).toEqual([]);
  expect(await findings(note(equation(mr("V = 0.35 m³"))), note(equation(mr("V = 0.30 m³"))))).toEqual([]);
});
