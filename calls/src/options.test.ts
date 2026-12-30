// A program in no typed language: an option that a call does not have, one of another kind and what is no file's bytes
// are refused by name in every call, and never passed over.
import { expect, test } from "vitest";
import { change, check, compare, cut, join, make, origin, read, type JoinOptions, type ReadOptions, type Refusal, type WordReading } from "./index.ts";
import { deckOf, textBox } from "./testing/deck.ts";
import { para, run, word } from "./testing/word.ts";

const file = word(para(run("The gate is shut at dusk.")));
const author = "Ann Teal";
const CALLS: Readonly<Record<string, (o: object, f?: Uint8Array) => Promise<unknown>>> = {
  read: (o, f = file) => read(f, o),
  change: (o, f = file) => change(f, [{ find: "dusk", text: "dawn" }], { author, ...o }),
  compare: (o, f = file) => compare(file, f, o),
  join: (o, f = file) => join({ base: file, theirs: file, now: f }, { author, ...o }),
  cut: (o, f = file) => cut(f, [{ at: 0 }], o),
  check: (o, f = file) => check(f, o),
  origin: (o, f = file) => origin(f, [file], o),
  make: (o, f = file) => make({ as: "copy", of: f, changes: "keep" }, o),
};
const why = (r: unknown): readonly Refusal[] => (r as { readonly refused?: readonly Refusal[] }).refused ?? [];

test("every call is refused where its signal was aborted before, and where what is given is no signal", async () => {
  for (const [name, call] of Object.entries(CALLS))
    for (const [signal, code] of [[AbortSignal.abort(), "stopped"], ["soon", "signal_unread"]]) expect(why(await call({ signal })), name).toMatchObject([{ edit: null, code }]);
});

test("each call names the option that it does not have with those it has, takes an undefined one for none, and refuses what is no file's bytes", async () => {
  for (const [name, call] of Object.entries(CALLS)) {
    const [r] = why(await call({ colour: "red" }));
    expect(r).toMatchObject({ edit: null, code: "options_unread" });
    expect(r?.said).toMatch(new RegExp(`^\`${name}\` has no \`colour\`\\. It has .*\`signal\``, "u"));
    expect(why(await call({ colour: undefined, signal: undefined }))).toEqual([]);
    expect(why(await call({}, "gate.docx" as unknown as Uint8Array))[0]?.code).toBe(name === "make" ? "ask_unread" : "file_unread");
    expect(why(await call({}, file.slice().buffer as unknown as Uint8Array))).toEqual([]);
  }
});

const WRONG: readonly (readonly [name: string, options: object, code: string, said: string])[] = [
  ["change", { tracked: "no" }, "options_unread", "`tracked` is true or false."],
  ["change", { allOrNothing: "no" }, "options_unread", "`allOrNothing` is true or false."],
  ["change", { books: { "Rates.xlsx": "bytes" } }, "books_unread", ""],
  ["change", { limitMs: "5" }, "limit_unread", ""],
  ["join", { prefer: "mine" }, "options_unread", '`prefer` is "now" or "theirs".'],
  ["join", { only: "id" }, "only_unread", ""],
  ["join", { now: "2027-03-02" }, "date_unread", "`now` is a Date."],
  ["join", { date: new Date("2027-03-02") }, "options_unread", "The day is `now` in every call, and none has `date`."],
  ["join", { never: ["Teal"] }, "never_unread", ""],
  ["read", { only: "fact" }, "options_unread", '`only` is "facts".'],
  ["read", { slide: "2" }, "options_unread", "`slide` is a whole number."],
  ["read", { pages: 3 }, "pages_unread", ""],
  ["cut", { styles: "some" }, "styles_unread", ""],
  ["cut", { beside: "yes" }, "options_unread", "`beside` is true or false."],
];
test("an option of another kind than the call takes is refused by its name", async () => {
  for (const [name, options, code, said] of WRONG) {
    const [r] = why(await CALLS[name]?.(options));
    expect([r?.code, r?.said], `${name} ${JSON.stringify(options)}`).toEqual([code, expect.stringContaining(said)]);
  }
});

test("options that are no object, a file left out of three and a list that is none are refused, and nothing is thrown", async () => {
  expect(why(await read(file, "facts" as unknown as ReadOptions))[0]?.code).toBe("options_unread");
  const two = { base: file, theirs: file } as unknown as Parameters<typeof join>[0];
  expect(why(await join(two, { author }))[0]?.said).toBe("`now` is the bytes of a file, in a Uint8Array.");
  expect(why(await join(null as unknown as typeof two, { author } as JoinOptions))[0]?.code).toBe("file_unread");
  expect(why(await origin(file, file as unknown as Uint8Array[]))[0]?.code).toBe("file_unread");
});

test("one set of options goes with every call, each of which takes its own", async () => {
  const all = { author, now: new Date("2027-03-02T09:00:00Z"), tracked: true, prefer: "now", find: "gate", styles: [], limitMs: 5000 };
  for (const call of Object.values(CALLS)) expect(why(await call(all))).toEqual([]);
  const theirs = word(para(run("The gate is shut at dawn.")));
  const r = await join({ base: file, theirs, now: file }, all as JoinOptions);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  const { lines } = (await read(r.file)) as WordReading;
  expect(new Set(lines.flatMap((l) => l.pending.map((p) => p.date)))).toEqual(new Set(["2027-03-02T09:00:00Z"]));
});

test("options are looked at alike for each format", async () => {
  const deck = deckOf([{ layout: "Title Only", pieces: [textBox("Aside", 2, "Berths")] }]);
  expect(why(await join({ base: deck, theirs: deck, now: deck }, { author, only: "id" as unknown as string[] }))[0]?.code).toBe("only_unread");
  expect(why(await join({ base: deck, theirs: deck, now: deck }, { author, now: new Date("no day") }))[0]?.code).toBe("date_unread");
});
