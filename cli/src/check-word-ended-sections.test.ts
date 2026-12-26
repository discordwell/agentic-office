// ao check on the sections of a Word file after a script took paragraphs out: one that ended a section, whose pages take
// over the set-up of the section after it, and all that a section held but its break, which leaves an empty page.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const HEADS = ["Heron Rowers, terms", "Plan of the berths"].map((words, k) => ({ id: `rIdH${k + 1}`, file: `header${k + 1}.xml`, kind: "header" as const, blocks: para(words) }));
const size = (w: number, h: number): string => `<w:pgSz w:w="${w}" w:h="${h}"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>`;
const [UP, SIDE] = [size(11906, 16838), size(16838, 11906)];
const head = (k: number): string => `<w:headerReference w:type="default" r:id="rIdH${k}"/>`;
const set = (page: string, named = "", type = ""): string => `<w:sectPr>${named}${type}${page}</w:sectPr>`;
/** The paragraph of no words that ends a section, as python-docx's `add_section` writes it. */
const end = (section: string): string => `<w:p><w:pPr>${section}</w:pPr></w:p>`;
const terms = para("The boats lie at the quay from May on.") + para("They are lifted out in October.");
const plan = para("The skiffs lie at the slipway.") + para("The gigs lie along the wall.");
const dues = para("Dues are paid in April.");

async function said(now: string, was: string): Promise<string[]> {
  const files = [now, was].map((blocks) => wordFileWithParts("Quay.docx", blocks, HEADS));
  const { text } = await runAo(["check", files[0] ?? "", "--against", files[1] ?? ""], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const [first, second, last] = [end(set(UP, head(1))), end(set(SIDE, head(2))), set(UP, head(1))];
const whole = terms + first + plan + second + dues + last;

it("names pages that lie on their side, or stand upright, since the paragraph that ended their section went", async () => {
  expect(await said(terms + plan + second + dues + last, whole)).toEqual([
    '- the text: the pages from "The boats lie at the quay from May on." to "They are lifted out in October." lie on their side and show the header "Plan of the berths" in place of "Heron Rowers, terms" now, as those from "The skiffs lie at the slipway." on do: the paragraph that ended their section is gone, and the set-up of a later one holds for them. Put a paragraph after "They are lifted out in October." whose w:pPr holds the w:sectPr that the old file has there.',
  ]);
  expect(await said(terms + first + plan + dues + last, whole)).toEqual([
    '- the text: the pages from "The skiffs lie at the slipway." to "The gigs lie along the wall." stand upright and show the header "Heron Rowers, terms" in place of "Plan of the berths" now, as those from "Dues are paid in April." on do: the paragraph that ended their section is gone, and the set-up of a later one holds for them. Put a paragraph after "The gigs lie along the wall." whose w:pPr holds the w:sectPr that the old file has there.',
  ]);
});

it("names text that runs in columns since then, and says nothing of a section that went with its words", async () => {
  const flows = '<w:type w:val="continuous"/>';
  const letter = (ended: string): string => terms + ended + plan + set(`${UP}<w:cols w:num="2" w:space="720"/>`, "", flows);
  expect(await said(letter(""), letter(end(set(UP))))).toEqual([
    '- the text: the text from "The boats lie at the quay from May on." to "They are lifted out in October." runs in 2 columns now, as that from "The skiffs lie at the slipway." on does: the paragraph that ended its section is gone, and the set-up of a later one holds for it. Put a paragraph after "They are lifted out in October." whose w:pPr holds the w:sectPr that the old file has there.',
  ]);
  const gone = await said(terms + first + dues + last, whole);
  expect(gone.filter((l) => /section is gone, and|empty/u.test(l))).toEqual([]);
});

it("names the empty page of a section whose words went and whose break stayed", async () => {
  expect(await said(terms + first + second + dues + last, whole)).toEqual([
    '- the text: an empty landscape page stands between "They are lifted out in October." and "Dues are paid in April.": the section that made it holds nothing any more, and its break is there still. Take out the paragraph whose w:pPr holds the w:sectPr of the empty section.',
  ]);
  expect(await said(terms + first + plan + second + last, whole)).toEqual([
    '- the text: an empty page ends the file, after "The gigs lie along the wall.": the section that made it holds nothing any more, and its break is there still. Take the section out: put the w:sectPr of the section before it in place of the last one in w:body, and take out the paragraph that held it.',
  ]);
  // One that was empty before, and one that goes on upon the page before it.
  const empty = terms + first + second + dues + last;
  expect(await said(empty.replace("in April", "in May"), empty)).toEqual([]);
  const flowing = second.replace("<w:pgSz", '<w:type w:val="continuous"/><w:pgSz');
  expect(await said(terms + first + flowing + dues + last, terms + first + plan + flowing + dues + last)).toEqual([]);
});
