// ao check on slide numbers that are typed, at the slides' feet and in the agenda, once a slide went in or out.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PARTS = ["Loads", "Crews", "Repairs", "Costs"];
const typed = (name: string, lines: readonly string[], [x, y, w, h]: readonly [number, number, number, number]): GPiece => ({ kind: "shape", name, textBox: true, box: box(x, y, w, h), body: { paras: lines.map((text) => ({ runs: [{ text, size: 14 }] })) } });
interface Made {
  readonly parts?: readonly string[];
  /** What is typed at each slide's foot, by its place, and the numbers of the agenda. */
  readonly foot?: (n: number) => string;
  readonly agenda?: readonly string[];
}
function deck({ parts = PARTS, foot = (n) => `${n} / ${parts.length + 1}`, agenda = parts.map((p, k) => `${p} ..... ${k + 2}`) }: Made): readonly GSlide[] {
  const slide = (title: string, k: number, piece: GPiece): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), piece, ...(foot(k) === "" ? [] : [typed("Foot", [foot(k)], [11.6, 7, 1.2, 0.3])])] });
  return [slide("What we will cover", 1, typed("Agenda", agenda, [1, 2, 8, 4])), ...parts.map((p, k) => slide(p, k + 2, typed("Words", [`What the crews told us about ${p.toLowerCase()} in the year.`], [1, 2, 9, 1])))];
}
async function said(now: Made, was: Made): Promise<string[]> {
  const file = (name: string, made: Made): string => written(name, smallDeck("River", deck(made)));
  const { text } = await runAo(["check", file("River.pptx", now), "--against", file("River, as it was.pptx", was)], { PATH: "" });
  return text.split("\n").filter((l) => /typed|names slide/u.test(l));
}
const MORE = ["Loads", "Locks", "Crews", "Repairs", "Costs"];
const old = (n: number): string => ["1 / 5", "2 / 5", "3 / 6", "3 / 5", "4 / 5", "5 / 5"][n - 1] ?? "";
const agenda = PARTS.map((p, k) => `${p} ..... ${k + 2}`);

it("names typed numbers that stayed as they were where a slide was put in", async () => {
  expect(await said({ parts: MORE, foot: old, agenda }, {})).toEqual([
    '- slides 1, 2 and 4-6: their numbers are typed and are those of the deck as it was: slide 1 says "1 / 5", and the deck has 6 slides. Type each anew, with the count of the slides where it is given.',
    '- slide 1: "Crews ..... 3" names slide 4 now and 2 more lines have the number of a slide as it was. Type the numbers of the slides as they stand now.',
  ]);
});

it("names the one number that is off since the last slide but one was taken out", async () => {
  const foot = (n: number): string => String(n);
  const less = { parts: ["Loads", "Crews", "Costs"], foot: (n: number) => ["1", "2", "3", "5"][n - 1] ?? "", agenda: PARTS };
  expect(await said(less, { foot, agenda: PARTS })).toEqual(["- slide 4: the slide's number is typed and is that of the deck as it was: slide 4 says \"5\". Type its own there."]);
});

it("says nothing where they were typed anew, or never counted the slides", async () => {
  expect(await said({ parts: MORE }, {})).toEqual([]);
  const never = { foot: () => "", agenda: ["Loads 12", "Crews 40", "Repairs 7", "Costs 31"] };
  expect(await said({ parts: MORE, ...never }, never)).toEqual([]);
});
