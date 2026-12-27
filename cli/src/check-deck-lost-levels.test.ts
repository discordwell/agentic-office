// Points that stood under another one of a slide's list, where the text was written anew: ao check names those that
// stand beside it now, as after a script that writes a list's lines without their levels, and nothing where they kept
// them or where the point above them went.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A deck of one slide with a list, a point a line, each under the last one with fewer gaps before it. */
const deck = (name: string, ...lines: readonly string[]): string => {
  const paras = lines.map((l) => ({ runs: [{ text: l.trim() }], level: 1 + (l.length - l.trimStart().length) }));
  return written(`${name}.pptx`, smallDeck(name, [{ layout: "Title and Content", pieces: [titleOf("What may go wrong"), { kind: "shape", name: "Content 2", ph: { type: "body", idx: 1 }, body: { paras } }] }]));
};
const said = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], {})).text.split("\n").filter((l) => l.startsWith("- "));

const TIDE = ["The tide is late", " A second pilot stands by"];
const ROPE = ["The ropes wear out", " New ones are ordered"];
const was = (): string => deck("Ferry", ...TIDE, ...ROPE, "The crane is slow", " It is oiled each week");

it("names the points of a list that lost their level, by the words that stand", async () => {
  const flat = [...TIDE, ...ROPE, "The crane is slow", "It is oiled each week"].map((l) => l.trim());
  expect(await said(deck("Port", ...flat), was())).toEqual([
    '- slide 1 "What may go wrong": 3 points stood a level under the one above them and stand beside it now: "A second pilot stands by", "New ones are ordered" and "It is oiled each week". Put them under it again (python-pptx: paragraph.level = 1), or say in your reply that they are points of their own.',
  ]);
  expect(await said(deck("Port", ...TIDE, ...ROPE, "The crane is slow", "It is oiled each week"), was())).toEqual([
    '- slide 1 "What may go wrong": "It is oiled each week" stood a level under the point above it and stands beside it now. Put it under it again (python-pptx: paragraph.level = 1), or say in your reply that it is a point of its own.',
  ]);
});

it("names one written anew that stands beside its point, where the others of the list stand under theirs", async () => {
  expect(await said(deck("Port", ...TIDE, ...ROPE, "The mooring post leans", "We set a new one in May"), was())).toEqual([
    '- slide 1 "What may go wrong": "We set a new one in May" took the place of a point a level under the one above it and stands beside that now. Put it under it again (python-pptx: paragraph.level = 1), or say in your reply that it is a point of its own.',
  ]);
});

it("says nothing of points that kept their level, whose own point went, or that a list of another length has", async () => {
  expect(await said(deck("Port", ...TIDE, ...ROPE, "The mooring post leans", " We set a new one in May"), was())).toEqual([]);
  expect(await said(deck("Port", ...TIDE, "New ones are ordered", "The crane is slow", " It is oiled each week"), was())).toEqual([]);
  expect(await said(deck("Port", ...TIDE, ...ROPE, "The mooring post leans"), was())).toEqual([]);
  expect(await said(deck("Port", "The post leans", "The gate sticks", "The bell is cracked", "The boards rot", "The lamp is out", "The steps are wet"), was())).toEqual([]);
});

it("reads the levels that a list's typed marks show, by their gaps or by a second kind of mark, where real bullets took their place", async () => {
  const typed = (name: string, ...lines: readonly string[]): string =>
    written(`${name}.pptx`, smallDeck(name, [{ layout: "Title and Content", pieces: [titleOf("What may go wrong"), { kind: "shape", name: "Content 2", ph: { type: "body", idx: 1 }, body: { paras: lines.map((text) => ({ runs: [{ text }], level: 1 })) } }] }]));
  const points = ["The tide is late", "A second pilot stands by", "The ropes wear out", "New ones are ordered"];
  const flat = [
    '- slide 1 "What may go wrong": 2 points stood a level under the one above them, by the marks typed before them, and stand beside it now: "A second pilot stands by" and "New ones are ordered". Put them under it again (python-pptx: paragraph.level = 1), or say in your reply that they are points of their own.',
  ];
  const of = (...marks: readonly string[]): string => typed("Ferry", ...points.map((p, k) => `${marks[k] ?? ""}${p}`));
  expect(await said(typed("Port", ...points), of("- ", "* ", "- ", "* "))).toEqual(flat);
  expect(await said(typed("Port", ...points), of("- ", "  - ", "- ", "\t- "))).toEqual(flat);
  expect(await said(deck("Port", ...points.map((p, k) => (k % 2 === 0 ? p : ` ${p}`))), of("- ", "* ", "- ", "* "))).toEqual([]);
  // Two notes under a list, and a list with one kind of mark, have no level more.
  expect(await said(typed("Port", ...points), of("- ", "- ", "* ", "* "))).toEqual([]);
  expect(await said(typed("Port", ...points), of("- ", "- ", " - ", "- "))).toEqual([]);
});
