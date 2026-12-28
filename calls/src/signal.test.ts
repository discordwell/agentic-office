// A signal stops any call: at once, with nothing of it kept, and without a trace in what other calls answer. While a call
// works, the program's event loop turns.
import { describe, expect, test } from "vitest";
import { change, check, compare, cut, forget, join, make, origin, read, type CallOptions } from "./index.ts";
import { isOpen } from "./open.ts";
import { BY } from "./testing/calls.ts";
import { ITEM, para, run, word } from "./testing/word.ts";

const file = word(para(run("The loft is swept weekly.")) + para(run("The gate is shut at dusk.")));
/** Long enough that every call on it works in many steps, and another file for each name, of which nothing is known yet. */
const longOf = (name: string): Uint8Array =>
  word(Array.from({ length: 1500 }, (_, k) => para(run(`Berth ${k} is let to one boat of ${name}, and its keys hang by the door.`), k % 3 === 0 ? { props: ITEM } : {})).join(""));
const by = { author: "Ann Teal" };

const CALLS: Readonly<Record<string, (f: Uint8Array, o: CallOptions) => Promise<{ readonly ok: boolean }>>> = {
  read: (f, o) => read(f, o),
  change: (f, o) => change(f, [{ find: "Berth 7 is", text: "Berth 7 was" }], { ...BY, ...o }),
  compare: (f, o) => compare(f, file, o),
  join: (f, o) => join({ base: f, theirs: file, now: f }, { ...by, ...o }),
  cut: (f, o) => cut(f, [{ at: 0 }], o),
  check: (f, o) => check(f, o),
  make: (f, o) => make({ as: "copy", of: f, changes: "keep" }, o),
  origin: (f, o) => origin(f, [file], o),
};
const STOPPED = { ok: false, refused: [{ edit: null, code: "stopped" }] };

describe.each(Object.entries(CALLS))("%s", (_, call) => {
  test("is refused where its signal was aborted before, and where what is given is no signal", async () => {
    expect(await call(file, { signal: AbortSignal.abort() })).toMatchObject(STOPPED);
    expect(await call(file, { signal: "soon" as unknown as AbortSignal })).toMatchObject({ ok: false, refused: [{ code: "signal_unread" }] });
  });
});

test.each(["read", "change", "compare", "join", "check"])("%s stops while it works, keeps nothing of the file, and answers when it is asked again", async (name) => {
  const [call, long, stop] = [CALLS[name] ?? read, longOf(name), new AbortController()];
  setTimeout(() => stop.abort());
  expect(await call(long, { signal: stop.signal })).toMatchObject(STOPPED);
  // What it was at ends at its next step.
  for (let k = 0; k < 3; k++) await new Promise((resolve) => setImmediate(resolve));
  expect(isOpen(long)).toBe(false);
  const answer = await call(long, { signal: new AbortController().signal });
  expect(answer.ok).toBe(true);
  forget();
  expect(await call(long, {})).toEqual(answer);
});

test("a call that is stopped takes no other with it that reads the same file", async () => {
  const [long, stop] = [longOf("Tern"), new AbortController()];
  setTimeout(() => stop.abort());
  const [stopped, one, two] = await Promise.all([read(long, { signal: stop.signal }), read(long), read(long, { signal: new AbortController().signal })]);
  expect(stopped).toMatchObject(STOPPED);
  expect(one.ok).toBe(true);
  expect(two).toEqual(one);
  expect(await read(long)).toEqual(one);
});

test("the program's event loop turns many times while a call works", async () => {
  const long = longOf("Heron");
  let turns = 0;
  let on = true;
  const count = (): void => {
    turns++;
    if (on) setImmediate(count);
  };
  setImmediate(count);
  expect((await change(long, [{ find: "Berth 9 is", text: "Berth 9 was" }], BY)).ok).toBe(true);
  on = false;
  expect(turns).toBeGreaterThan(3);
});

test("a join lets it turn between the lines that it makes one, so that a signal ends it there", async () => {
  const berths = (more: string): Uint8Array => word(Array.from({ length: 1500 }, (_, k) => para(run(`Berth ${k} is let to one boat, and its keys hang by the door${more}.`))).join(""));
  const [base, theirs] = [berths(""), berths(" of the office")];
  await read(base);
  await read(theirs);
  let [turns, on] = [0, true];
  const count = (): void => {
    turns++;
    if (on) setImmediate(count);
  };
  setImmediate(count);
  expect((await join({ base, theirs, now: base }, by)).ok).toBe(true);
  on = false;
  // Between its steps alone it turns some four times, however long it takes.
  expect(turns).toBeGreaterThan(12);
});

test("a call works on the bytes as they were when it was made, and gives back the caller's own where nothing changed", async () => {
  const long = longOf("Gull");
  const mine = new Uint8Array(long);
  const [reading, joining] = [read(mine), join({ base: long, theirs: mine, now: long }, by)];
  mine.fill(0);
  expect(await reading).toEqual(await read(long));
  const joined = await joining;
  expect(joined.ok && joined.file === long && joined.changes.length === 0).toBe(true);
});
