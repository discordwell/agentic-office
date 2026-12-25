// ao check on a form of text fields a person is to fill in: named where a field holds no character at all, so that no
// place to type is seen, and not where it holds Word's own wide spaces, a prompt, or stood so in the old file.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { fld, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A line of the form: its label and a text field that shows `text`. */
const line = (label: string, name: string, text: string): string =>
  `<w:p>${run(`${label}: `)}<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="${name}"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>${fld("separate")}<w:r><w:t xml:space="preserve">${text}</w:t></w:r>${fld("end")}</w:p>`;
const WIDE = "\u2002".repeat(5);
const form = (boat: string, berth: string, day: string): string =>
  wordFile("Berth form.docx", line("Boat", "Boat", boat) + line("Berth", "Berth", berth) + line("Day", "Day", day));

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- the form"));
}

it("names the text fields of a form that hold nothing, and how Word shows an empty one", async () => {
  const now = form("", "", "");
  const said =
    '- the form: its 3 text fields hold nothing, not even spaces, so nobody sees where to type. Put five wide spaces (U+2002) in the result of each, the w:t between its "separate" and its "end", as Word does itself, with xml:space="preserve".';
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, form(WIDE, WIDE, WIDE))).toEqual([said]);
  expect(await findings(form(WIDE, "", "Give the day"))).toEqual([
    expect.stringContaining("the form: a text field holds nothing, not even spaces, so nobody sees where to type. Put five"),
  ]);
});

it("says nothing of fields that show their place or a prompt, or that held nothing before", async () => {
  expect(await findings(form(WIDE, "Give the berth", " "))).toEqual([]);
  expect(await findings(form("", "", "Monday"), form("", "", ""))).toEqual([]);
});
