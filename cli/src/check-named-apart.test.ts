// ao check on an address and a short form that stayed beside a name that is another since the change.
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /is the address of|was short for/u.test(l));
}
const rules = (...lines: string[]): string => wordFile("Quay.docx", `${para("What those who row from the quay should know of it.")}${lines.map((l) => para(l)).join("")}${para("Tea is on the slipway.")}`);
const ADDRESS = "Write the address of the one who is named now; where nobody gave it, leave this one and name it in your reply.";
const SHORT = "Make the short form and the name agree wherever they stand; where nobody said which short form is to be, name it in your reply.";

it.each<[address: string, was: readonly string[], now: readonly string[], at: string]>([
  ["marta.lind@quay.example", ["Ask Marta Lind (marta.lind@quay.example) for a key."], ["Ask Tove Berg (marta.lind@quay.example) for a key."], "Ask Tove Berg (marta.lind@quay.example) for a key."],
  ["mlind@quay.example", ["Treasurer", "Marta Lind", "mlind@quay.example"], ["Treasurer", "Tove Berg", "mlind@quay.example"], "mlind@quay.example"],
])("names an address that is another person's now: %s", async (address, was, now, at) => {
  expect(await said(rules(...now), rules(...was))).toEqual([`- the text ("${at}"): "${address}" is the address of Marta Lind, and the file names Tove Berg there now. ${ADDRESS}`]);
});

it("names it in a row of a workbook, and counts the others", async () => {
  const book = (...names: string[]): string => {
    const s = new XSheet("People");
    for (const [k, row] of [["Name", "Address"], [names[0] ?? "", "marta.lind@quay.example"], [names[1] ?? "", "ines.ode@quay.example"]].entries()) s.line(k + 1, 1, row.map((v) => ({ v })));
    return bookFile("People.xlsx", [s]);
  };
  expect(await said(book("Tove Berg", "Per Strand"), book("Marta Lind", "Ines Ode"))).toEqual([
    `- People!A2:B2 ("Tove Berg | marta.lind@quay.example"): "marta.lind@quay.example" is the address of Marta Lind, and the file names Tove Berg there now; so does one more: "ines.ode@quay.example". ${ADDRESS}`,
  ]);
});

it.each<[short: string, was: string, now: string, old: string, own: string]>([
  ["HOS", "The Heron Oar Society (HOS) meets in May.", "The Tern Oar Society (HOS) meets in May.", "Heron Oar Society", "Tern Oar Society"],
  ["IO", "The key is with Ines Ode (IO) on weekdays.", "The key is with Marta Lind (IO) on weekdays.", "Ines Ode", "Marta Lind"],
])("names a short form of another name: %s", async (short, was, now, old, own) => {
  expect(await said(rules(now), rules(was))).toEqual([expect.stringContaining(`"${short}" was short for "${old}", and "${own}" stands before it now. ${SHORT}`)]);
});

it.each<[was: string, now: string]>([
  ["Ask Marta Lind (marta.lind@quay.example) for a key.", "Ask Tove Berg (tove.berg@quay.example) for a key."],
  // A married name, an address of the office, a colleague beside the one who has the address.
  ["Ask Marta Lind (marta.lind@quay.example) for a key.", "Ask Marta Berg (marta.lind@quay.example) for a key."],
  ["Ask Marta Lind (keys@quay.example) for a key.", "Ask Tove Berg (keys@quay.example) for a key."],
  ["Ask Marta Lind (marta.lind@quay.example) for a key.", "Ask Marta Lind or Tove Berg (marta.lind@quay.example) for a key."],
  ["Growers write to growers@quay.example.", "Members write to growers@quay.example."],
  ["The Heron Oar Society (HOS) meets in May.", "The Tern Oar Society (TOS) meets in May."],
  ["The United Nations (UN) sent a boat to the quay.", "Die Vereinten Nationen (UN) schickten ein Boot."],
  ["Ask Ines Ode, chair of the Heron Oar Society (HOS).", "Ask Tove Berg, chair of the Heron Oar Society (HOS)."],
  // A PDF whose letters lie apart is read with a space in a word.
  ["The Heron Oar Society (HOS) meets in May.", "The Heron Oar So ciety (HOS) meets in June."],
  ["The Heron Oar Society (HOS) meets in May.", "The Heron oar society (HOS) meets in May."],
])("says nothing where they belong together or nobody can tell: %s", async (was, now) => {
  expect(await said(rules(now), rules(was))).toEqual([]);
});
