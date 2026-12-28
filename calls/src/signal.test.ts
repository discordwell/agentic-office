// A signal stops any call: at once, with nothing of it kept, and without a trace in what other calls answer. While a call
// works, the program's event loop turns.
import { describe, expect, test } from "vitest";
import { change, check, compare, cut, forget, join, make, origin, read, type CallOptions } from "./index.ts";
import { isOpen } from "./open.ts";
import { BY, named } from "./testing/calls.ts";
import { ITEM, para, run, word } from "./testing/word.ts";

const file = word(para(run("The loft is swept weekly.")) + para(run("The gate is shut at dusk.")));
/** Long enough that every call on it works in many steps. */
const long = word(Array.from({ length: 1500 }, (_, k) => para(run(`Berth ${k} is let to one boat, and its keys hang by the door.`), k % 3 === 0 ? { props: ITEM } : {})).join(""));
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
  const call = CALLS[name] ?? read;
  const plain = await call(long, {});
  forget();
  const stop = new AbortController();
  setTimeout(() => stop.abort());
  expect(await call(long, { signal: stop.signal })).toMatchObject(STOPPED);
  // What it was at ends at its next step.
  for (let k = 0; k < 3; k++) await new Promise((resolve) => setImmediate(resolve));
  expect(isOpen(long)).toBe(false);
  expect(await call(long, { signal: new AbortController().signal })).toEqual(plain);
});

test("a call that is stopped takes no other with it that reads the same file", async () => {
  const plain = await read(long);
  forget();
  const stop = new AbortController();
  setTimeout(() => stop.abort());
  const [stopped, one, two] = await Promise.all([read(long, { signal: stop.signal }), read(long), read(long, { signal: new AbortController().signal })]);
  expect(stopped).toMatchObject(STOPPED);
  expect(one).toEqual(plain);
  expect(two).toEqual(plain);
});

test("the program's event loop turns many times while a call works", async () => {
  forget();
  let turns = 0;
  let on = true;
  const count = (): void => {
    turns++;
    if (on) setImmediate(count);
  };
  setImmediate(count);
  const edit = { line: await named(long, "Berth 9 is"), text: "Berth 9 is empty." };
  const before = turns;
  expect((await change(long, [edit], BY)).ok).toBe(true);
  on = false;
  expect(turns - before).toBeGreaterThan(3);
});

test("a call works on the bytes as they were when it was made, and gives back the caller's own where nothing changed", async () => {
  const mine = new Uint8Array(long);
  const [reading, joining] = [read(mine), join({ base: long, theirs: mine, now: long }, by)];
  mine.fill(0);
  expect(await reading).toEqual(await read(long));
  const joined = await joining;
  expect(joined.ok && joined.file === long && joined.changes.length === 0).toBe(true);
});
