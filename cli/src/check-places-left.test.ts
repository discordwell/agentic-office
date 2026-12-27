// ao check on places that a script was to fill in and did not, "{name}" from a string that was never formatted, "%s",
// "£NaN" or "to undefined", in each kind of file. Silent where the file had such places before, where they are a mail
// merge's own, and of braces and words that mean something else.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const FIX = "Write what each was to show, or, if somebody is to fill it in, name that in your reply.";
async function found(now: string, was: string): Promise<string[]> {
  return (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.includes("a script was to fill in"));
}
const letter = (...lines: readonly string[]): string => wordFile("Letter.docx", para("The boats lie at the long quay.") + lines.map((l) => para(l)).join(""));

it("names places of a script left in a letter", async () => {
  expect(await found(letter("Dear {name}, the slip costs £{fee:,.2f} for the year."), letter())).toEqual([`- the text: places that a script was to fill in stand in the words: "{name}", "{fee:,.2f}". ${FIX}`]);
  for (const [line, shown] of [["Dear ${owner}, your boat is ready.", "${owner}"], ["Dear %s, your boat is ready.", "%s"], ["Dear %(name)s, your boat is ready.", "%(name)s"], ["The slip costs £NaN for the year.", "£NaN"], ["The slip was let to undefined for the summer.", "to undefined"], ["Dear None, your boat is ready.", "Dear None"]] as const)
    expect(await found(letter(line), letter())).toEqual([expect.stringContaining(`stand in the words: "${shown}".`)]);
});

it("says nothing of a template's own places, nor of other braces and signs", async () => {
  expect(await found(letter("Dear {name}, bring {things}."), letter("Dear {name}, come by noon."))).toEqual([]);
  expect(await found(letter("Dear {{name}}, your boat is ready.", "Dear «Name», your boat is ready.", "The set {a, b} has two members.", "Some 5 %s of the boats were late.", "Write to {tove.berg}@quay.example.", "None of the boats was late: the limit is undefined."), letter())).toEqual([]);
});

it("says nothing of a place in a message that the text quotes, and names one in its own words", async () => {
  expect(await found(letter("The list sends “Hello {name}, your turn to sweep the loft is on {date}.” each Friday."), letter())).toEqual([]);
  expect(await found(letter("“The Heron” is let to {owner} from May."), letter())).toEqual([expect.stringContaining('"{owner}"')]);
});

it("leaves what a class diagram says of a thing in braces, and names it where there is no diagram", async () => {
  expect(await found(letter("«FeatureType» Berth", "+ boats: Boat [0..*] {ordered}"), letter())).toEqual([]);
  expect(await found(letter("«FeatureType» Berth", "+ boats: Boat {number}"), letter())).toEqual([expect.stringContaining('"{number}"')]);
  expect(await found(letter("Your oars were {ordered} in May."), letter())).toEqual([expect.stringContaining('"{ordered}"')]);
});

it("names them on a slide, in a workbook and on a PDF's page", async () => {
  const deck = (text: string): string => written("Boats.pptx", smallDeck("Boats", [{ layout: "Title and Content", pieces: [titleOf("The boats"), contentOf([text])] }]));
  expect(await found(deck("The {boat} lies at the long quay"), deck("The Gig lies at the long quay"))).toEqual([expect.stringContaining('"{boat}"')]);
  const book = (text: string): string => {
    const s = new XSheet("Boats");
    s.line(1, 1, [{ v: "Boat" }, { v: "Note" }]);
    s.line(2, 1, [{ v: "Gig" }, { v: text }]);
    return bookFile("Boats.xlsx", [s]);
  };
  expect(await found(book("let to {owner}"), book("let to Tove Berg"))).toEqual([expect.stringContaining('"{owner}"')]);
  const page = (text: string): string => written("Boats.pdf", drawnPdf([[words(72, 60, "The boats", "B 20"), words(72, 110, text)]]));
  expect(await found(page("The slip is let to {owner} from May."), page("The slip is let to Tove Berg from May."))).toEqual([expect.stringContaining('"{owner}"')]);
});

it("leaves the names by which a survey's form reads its own answers", async () => {
  const form = (rows: readonly (readonly [string, string])[]): string => {
    const s = new XSheet("survey");
    s.line(1, 1, [{ v: "name" }, { v: "relevant" }]);
    rows.forEach(([name, asked], k) => s.line(k + 2, 1, [{ v: name }, { v: asked }]));
    return bookFile("Survey.xlsx", [s]);
  };
  const all = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.includes("moored"));
  const was = form([["moored", ""], ["berth", "${moored} = 'yes'"], ["buoy", "${moored} = 'no'"], ["dues", "asked where ${moored} = 'yes'"]]);
  const now = form([["moored", ""], ["berth", "yes"], ["buoy", "no"], ["fee", "asked of them where ${moored} = 'yes'"]]);
  expect(await all(now, was)).toEqual([]);
  expect(await all(form([["berth", "asked of them where ${moored} = 'yes'"]]), form([["berth", "asked of them"]]))).toEqual([expect.stringContaining('"${moored}"')]);
});
