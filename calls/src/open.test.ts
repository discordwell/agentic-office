// The files held open between calls, which no answer shows.
import { expect, test } from "vitest";
import { forget } from "./index.ts";
import { openFile } from "./open.ts";
import { changed, reading } from "./testing/calls.ts";
import { para, run, tracked, word } from "./testing/word.ts";

const FILE = (): Uint8Array =>
  word(para(run("The licence runs for a year.")) + para(run("Dues are ") + tracked("ins", 7, "paid ") + run("monthly.")));

test("a file read again, or changed from one held open, answers as one opened anew", async () => {
  const file = FILE();
  const first = await reading(file);
  const line = first.lines[0]?.line ?? "";
  const held = await changed(file, [{ line, text: "The licence runs for two years." }], { tracked: true });
  const then = await reading(held.file);
  forget();
  expect(await reading(file)).toEqual(first);
  forget();
  const anew = await changed(file, [{ line, text: "The licence runs for two years." }], { tracked: true });
  expect(anew).toEqual(held);
  forget();
  expect(await reading(anew.file)).toEqual(then);
});

test("what a caller does with its bytes, or with an answer, changes no later answer", async () => {
  const file = FILE();
  const first = await reading(file);
  const again = structuredClone(first);
  (first.lines[1]?.pending as unknown as object[]).pop();
  file.fill(0);
  expect(await reading(FILE())).toEqual(again);
});

test("a large file stays held beside what it became, and a third one takes the place of the first", () => {
  const large = (first: number): Uint8Array => new Uint8Array(30_000_000).fill(first, 0, 1);
  const [given, made, other] = [large(1), large(2), large(3)];
  const held = openFile(given);
  openFile(made);
  expect(openFile(given)).toBe(held);
  openFile(made);
  openFile(other);
  expect(openFile(given)).not.toBe(held);
  forget();
});
