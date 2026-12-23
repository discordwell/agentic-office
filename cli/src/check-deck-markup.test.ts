// ao check on a deck a script wrote with Markdown's marks, a program's codes or its word for no value left in the words.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const table = (...rows: readonly (readonly string[])[]): GPiece => ({ kind: "table", name: "Sails", box: box(1, 4.5, 8, 1.2), rows });
const deck = (lines: readonly string[], ...more: readonly GPiece[]): Uint8Array =>
  smallDeck("Sails", [
    { layout: "Title and Content", pieces: [titleOf("The sail loft"), contentOf(["Mend by the window"])] },
    { layout: "Title and Content", pieces: [titleOf("What to bring"), contentOf(lines), ...more] },
  ]);

async function said(now: Uint8Array, old: Uint8Array | null): Promise<string[]> {
  const against = old === null ? [] : ["--against", written("Sails, as it was.pptx", old)];
  const { text } = await runAo(["check", written("Sails.pptx", now), ...against], { PATH: "" });
  return text.split("\n").filter((l) => /marks|codes|a program/u.test(l));
}

it("names what a script left in the words of a slide, a line a kind", async () => {
  const now = deck(["**Bring a needle** and thread", "Wax\\nTwine", "Ask at the loft"], table(["Sail", "Feet"], ["Jib", "nan"]));
  const lines = [
    '- slide 2: Markdown\'s marks stand in the words: "**Bring a needle**". Give the words the look the marks mean, bold, a heading, a table or a link, and take the marks out.',
    '- slide 2: a program\'s codes stand in the words: "Wax\\nTwine". Write what each stands for, a new line for \\n, "&" for &amp;.',
    '- slide 2: a cell shows "nan", a program\'s word for no value. Write the value there, or leave the cell empty.',
  ];
  expect((await said(now, deck(["Ask at the loft"]))).toSorted()).toEqual(lines.toSorted());
  expect((await said(now, null)).toSorted()).toEqual(lines.toSorted());
  expect(await said(now, now)).toEqual([]);
});

it("says nothing of a writer's own stars and paths, nor in a deck about such marks", async () => {
  expect(await said(deck(["Wax from 4** a tin", "** while it lasts", "Kept in D:\\loft\\new\\lists"]), null)).toEqual([]);
  expect(await said(deck(["In Markdown, **words** are bold"]), null)).toEqual([]);
});
