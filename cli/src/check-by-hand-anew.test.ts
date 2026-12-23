// Words that a person typed by hand between two turns, and that the second of them put in other ones.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { isAnew } from "@agentic-office/service/ao/check";
import { handLost } from "./check/by-hand.ts";
import { limitOf } from "./limit.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const env = process.env;
/** What `c` has of the person's changes from `a` to `b` no more, and what it has in other words. */
async function told(a: string, b: string, c: string): Promise<{ lost: string[]; anew: string[] }> {
  const all = (await handLost(a, b, c, env, limitOf(env))) ?? [];
  const said = (is: boolean): string[] => all.filter((f) => isAnew(f) === is).map((f) => `${f.at}: ${f.seen}`);
  return { lost: said(false), anew: said(true) };
}
const FLASK = "A flask, you will be out for two hours";
const GONE = "the person changed this after your last turn, and the file has it no more";

it("names a line of a slide that was typed by hand and says it in other words now", async () => {
  const deck = (title: string, ...lines: string[]): string => written("Walk.pptx", smallDeck("Walk", [{ layout: "Title and Content", pieces: [titleOf(title), contentOf(lines)] }]));
  const [was, now] = [deck("What to bring", "Warm shoes", "A map"), deck("What to bring", "Warm shoes", FLASK, "A map")];
  expect(await told(was, now, deck("What to bring", "Warm shoes", "A flask for the walk", "A map"))).toEqual({ lost: [], anew: [`slide 1 "What to bring": "${FLASK}" is now "A flask for the walk"`] });
  expect(await told(was, now, deck("To bring", "Warm shoes", FLASK, "A good map"))).toEqual({ lost: [], anew: [] });
  // Another line in its place is not theirs in other words.
  expect(await told(was, now, deck("What to bring", "Warm shoes", "Lunch is at the inn", "A map"))).toEqual({ lost: [`slide 1 "What to bring": ${GONE}: "${FLASK}" is not there`], anew: [] });
});

it("names a sentence of a letter and a cell's remark in other words, but no slip put right, and a figure that went as lost", async () => {
  const letter = (...lines: string[]): string => wordFile("Letter.docx", lines.map((t) => para(t)).join(""));
  const [open, typed, last] = ["The boats go up on 3 October.", "Please bring the old key back to the harbour office befor the storms come, and ask Aske for a receit.", "Yours, the harbour"];
  const [was, now] = [letter(open, last), letter(open, typed, last)];
  expect(await told(was, now, letter(open, typed.replace("befor ", "before ").replace("receit", "receipt"), last))).toEqual({ lost: [], anew: [] });
  const politer = "Kindly return the old key to the harbour office before the first storm and obtain a receipt.";
  expect(await told(was, now, letter(open, politer, last))).toEqual({ lost: [], anew: [`the text: "${typed}" is now "${politer}"`] });
  const dated = letter(open, "Bring the old key back to the harbour office by 14 May.", last);
  expect(await told(was, dated, letter(open, "Bring the old key back to the harbour office in May.", last))).toEqual({ lost: [`the text: ${GONE}: "Bring the old key back to the harbour office by 14 May." is not there`], anew: [] });

  const list = (remark: string): string => {
    const s = new XSheet("Boats");
    [["Boat", "Remark"], ["Curlew", remark], ["Dunlin", "In the water"]].forEach((r, i) => s.line(i + 1, 1, r.map((v) => ({ v }))));
    return bookFile("Boats.xlsx", [s]);
  };
  expect(await told(list("Dry"), list("Leaks at the stern, wait for Aske"), list("Stern leak, awaiting repair"))).toEqual({ lost: [], anew: ['sheet "Boats": B2 ("Curlew", Remark): "Leaks at the stern, wait for Aske" is now "Stern leak, awaiting repair"'] });
});
