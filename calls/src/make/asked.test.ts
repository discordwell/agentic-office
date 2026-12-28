// make asked by a program in no typed language: what is no ask is refused by name, and nothing is thrown.
import { expect, test } from "vitest";
import { make, type MakeAsk } from "../index.ts";
import { para, run, word } from "../testing/word.ts";

const FILE = word(para(run("[Client]")));
const said = async (ask: unknown): Promise<string> => {
  const r = await make(ask as Extract<MakeAsk, { as: "deck" }>);
  return r.ok ? "made" : (r.refused[0]?.code ?? "");
};

test("an ask that lacks its file, its list or its words is refused, and null is as good as left out where it may be", async () => {
  const none = [null, {}, { as: "docx" }, { as: "word", fill: null, values: {} }, { as: "word", fill: FILE }, { as: "word", text: 5 }, { as: "word", parts: [{ name: "Rules" }] }, { as: "copy" }, { as: "pdf" }, { as: "workbook", sheets: [{ name: "Fees" }] }];
  expect(await Promise.all(none.map(said))).toEqual(none.map(() => "ask_unread"));
  expect(await said({ as: "word", like: null, text: null })).toBe("made");
});

test("a name that the ask does not have is refused with those it has, in what it holds as well", async () => {
  const fees = { name: "Fees", rows: [["Heron"]] };
  const part = { file: FILE, name: "Rules" };
  const asks: (readonly [unknown, number | null, string])[] = [
    [{ as: "word", txt: "# Berths" }, null, '`make` with `as: "word"` has no `txt`. It has `as`, `like`, `text`, `language`, `author` and `now`.'],
    [{ as: "deck", slides: ["Berths"] }, null, '`make` with `as: "deck"` has no `slides`. It has `as`, `like`, `language`, `author` and `now`.'],
    [{ as: "word", fill: FILE, values: {}, like: FILE }, null, "`make` with `fill` has no `like`."],
    [{ as: "workbook", sheets: [fees, { ...fees, cols: ["Boat"] }] }, 1, "`sheets[1]` has no `cols`. It has `name`, `columns` and `rows`."],
    [{ as: "workbook", sheets: [{ ...fees, columns: ["Boat", { heading: "Fee", fmt: "0.00" }] }] }, 0, "`sheets[0]`, `columns[1]` has no `fmt`."],
    [{ as: "word", parts: [part, { ...part, newPage: "no" }] }, 1, "`parts[1]`: `newPage` is true or false."],
    [{ as: "word", parts: [part], heads: "same" }, null, '`heads` is "own" or "one".'],
    [{ as: "copy", of: FILE, changes: "acept" }, null, '`changes` is "accept" or "reject" or "keep".'],
    [{ as: "copy", of: FILE, changes: "keep", keep: ["coments"] }, null, '`keep` is a list of what stays: "comments", "names", "hidden", "charts".'],
  ];
  for (const [ask, edit, words] of asks) {
    const r = await make(ask as Extract<MakeAsk, { as: "deck" }>);
    expect(r.ok ? "made" : r.refused[0]).toMatchObject({ edit, code: "ask_unread", said: expect.stringContaining(words) });
  }
});

test("null is as good as left out in what an ask holds, too", async () => {
  const now = new Date("2027-03-02T09:00:00Z");
  const joined = (more: object): Promise<unknown> => make({ as: "word", parts: [{ file: FILE, name: "Rules", ...more }], now });
  expect(await joined({ title: null, newPage: null })).toEqual(await joined({}));
});
