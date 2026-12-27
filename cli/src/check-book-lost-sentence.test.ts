// ao check on a form that a program filled in: a sentence whose cell now holds only what was to stand for its prompt is
// named, and one filled in where it stood, moved, or meant to go is not.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Declaration": its lines one under another in column A. */
function form(...lines: readonly string[]): string {
  const s = new XSheet("Declaration");
  for (const [k, v] of lines.entries()) s.line(k + 1, 1, [{ v }]);
  return bookFile("Keyholders.xlsx", [s]);
}

async function findings(old: string, now: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HEAD = "Declaration of the keyholders";
const LOCKED = "I declare that the boathouse was locked and the oars counted on [closing day]:";
const KEYS = "I declare that the keys were handed to the harbour office on a later day.";
const LINE = `- sheet "Declaration", A3: it said "${LOCKED}" and says only "14 November 2031" now. Put the sentence back with that in place of its prompt, unless the request asks for the sentence to go.`;

it("names a sentence of a form that what was to stand for its prompt took the place of", async () => {
  expect(await findings(form(HEAD, "[keyholder]", LOCKED, KEYS), form(HEAD, "Ottoline Quarrendish", "14 November 2031", KEYS))).toEqual([LINE]);
});

it("names it where a line was put in above it", async () => {
  expect(await findings(form(HEAD, LOCKED, KEYS), form("Filled in by hand", HEAD, "14 November 2031", KEYS))).toEqual([LINE]);
});

it("says nothing of a sentence filled in where it stands, said in another cell, or that tells what to write", async () => {
  const filled = LOCKED.replace("[closing day]", "14 November 2031");
  expect(await findings(form(HEAD, LOCKED, KEYS), form(HEAD, filled, KEYS))).toEqual([]);
  expect(await findings(form(HEAD, LOCKED, KEYS), form(HEAD, "14 November 2031", KEYS, filled))).toEqual([]);
  expect(await findings(form(HEAD, "Write the day the boathouse was locked, as [day month year]", KEYS), form(HEAD, "14 November 2031", KEYS))).toEqual([]);
});

it("leaves an entry of a list, a name in its brackets, that stands in another row now", async () => {
  const [tar, oil] = ["Tar for the hull and the rudder, 5 l [Black Swan]", "Linseed oil, 1 l"];
  const stores = (...of: readonly string[]): string => {
    const s = new XSheet("Stores");
    s.line(1, 1, [{ v: "Taken out" }, { v: "Store" }]);
    of.forEach((v, k) => s.line(k + 2, 1, [{ v: 48000 - 1700 * k - 13 * of.length }, { v }]));
    return bookFile("Stores.xlsx", [s]);
  };
  expect(await findings(stores(oil, tar, "Rope"), stores("Varnish", oil, tar, "Rope"))).toEqual([]);
});
