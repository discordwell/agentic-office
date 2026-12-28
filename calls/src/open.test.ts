// The files held open between calls, which no answer shows.
import { expect, test } from "vitest";
import { forget } from "./index.ts";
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

test("a version of a file held open, saved by another program, answers as one read alone", async () => {
  const clause = (k: number, words = `Clause ${k} stands as it was agreed between the two of them.`): string => para(run(words));
  const all = Array.from({ length: 900 }, (_, k) => clause(k));
  const theirs = word([...all.slice(0, 300), clause(300, "Clause 300 is theirs."), ...all.slice(301, 600), ...all.slice(601), clause(900)].join(""));
  await reading(word(all.join("")));
  const beside = await reading(theirs);
  const edit = [{ line: beside.lines[450]?.line ?? "", text: "Clause 450 is ours." }];
  const changedBeside = await changed(theirs, edit, { tracked: true });
  forget();
  expect(await reading(theirs)).toEqual(beside);
  expect(await changed(theirs, edit, { tracked: true })).toEqual(changedBeside);
});
