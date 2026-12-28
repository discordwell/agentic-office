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
