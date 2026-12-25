// ao check on a Word file whose header or text lost the tab between two words, so that they run into each other.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { begin, fld, para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TAB = "<w:r><w:tab/></w:r>";
const PAGE = `${begin(" PAGE ")}${run("1")}${fld("end")}`;
const line = (...runs: readonly string[]): string => `<w:p>${runs.join("")}</w:p>`;
const TEXT = para("The nets are dried on the upper racks.");
const file = (head: string, text = TEXT): string => wordFile("Racks.docx", text, head);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HEAD = line(run("Net racks"), TAB, run("Terms of letting"));

it("names the words of a header that run into each other, also where the first was written otherwise or a page's number follows", async () => {
  expect(await findings(file(line(run("Net racks"), run("Terms of letting"))), file(HEAD))).toEqual([
    '- the header: the tab between two words is gone and they run into each other: "racksTerms". Put the tab back between them.',
  ]);
  expect(await findings(file(line(run("From 1 March 2032"), run("Page "), PAGE)), file(line(run("From 3 March 2031"), TAB, run("Page "), PAGE)))).toEqual([
    '- the header: the tab between two words is gone and they run into each other: "2032Page". Put the tab back between them.',
  ]);
  expect(await findings(file(line(run("Net racks"), PAGE)), file(line(run("Net racks"), TAB, PAGE)))).toEqual([
    '- the header: the tab between two words is gone and they run into each other: "racks1". Put the tab back between them.',
  ]);
});

it("names those of the text, with a line break too", async () => {
  const at = (between: string): string => file(HEAD, TEXT + line(run("Upper racks"), between, run("Netmender")));
  expect(await findings(at(""), at("<w:r><w:br/></w:r>"))).toEqual([
    '- the text: the line break between two words is gone and they run into each other: "racksNetmender". Put the line break back between them.',
  ]);
});

it("says nothing where a space or other words stand between them now, or where they ran together before", async () => {
  expect(await findings(file(line(run("Net racks, "), run("Terms of letting"))), file(HEAD))).toEqual([]);
  expect(await findings(file(line(run("Net racks"), TAB, run("Terms"))), file(HEAD))).toEqual([]);
  const ran = line(run("Net racks"), run("Terms of letting"));
  expect(await findings(file(ran), file(ran + HEAD))).toEqual([]);
});
