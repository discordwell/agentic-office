// ao check on a Word file whose contents list is typed words with no pages, though its pages are numbered; and nothing
// for a list with pages, one of links, an agenda, a file with no page numbers, or one the old file had.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { begin, fld, PAGE_BREAK, para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const HEADS = ["1. Berths", "2. Fees", "3. Water and power", "4. Winter"];
const PARTS = HEADS.map((h) => para(h, "Heading1") + para(`What the board says of it.`)).join(PAGE_BREAK);
const NUMBERED = `<w:p>${begin(" PAGE ")}${run("1")}${fld("end")}</w:p>`;
const manual = (title: string, lines: string, footer: string | undefined = NUMBERED): string =>
  wordFile("Manual.docx", para(title, "Heading1") + lines + PAGE_BREAK + PARTS, footer);
const TYPED = HEADS.map((h) => para(h)).join("");

it("names a contents list typed as plain words, once", async () => {
  const now = manual("Contents", TYPED);
  const said =
    "- the contents list: its 4 entries are typed words with no page numbers, in a file whose pages are numbered. Make it a TOC field that holds its entries, each with its page: Word fills an empty one only when it is asked to.";
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, manual("Contents", ""))).toEqual([said]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("says nothing of an agenda, of links, or where no page is numbered", async () => {
  expect(await findings(manual("Agenda", TYPED))).toEqual([]);
  expect(await findings(manual("Contents", TYPED, para("Marina board")))).toEqual([]);
  const links = HEADS.map((h) => `<w:p><w:hyperlink w:anchor="_top">${run(h)}</w:hyperlink></w:p>`).join("");
  expect(await findings(manual("Contents", links))).toEqual([]);
});
